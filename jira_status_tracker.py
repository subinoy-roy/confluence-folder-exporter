"""
Jira Status Transition Tracker

For each ticket, finds when a given initial status was first reached,
then counts how many times every status was entered after that point.

Usage:
    python jira_status_tracker.py --jql "project = DM AND issuetype = Doc" \
        --initial-status "2. CFG-Create DR Doc." --reviewer "Reviewer Name" --output results.xlsx

    python jira_status_tracker.py --tickets DM-2052,DM-2053 \
        --initial-status "2. CFG-Create DR Doc." --reviewer "Reviewer Name" --output results.xlsx

    python jira_status_tracker.py --jql "project = DM AND issuetype = Doc and "Module[Dropdown]" in (INV, CMN, VSC)" \
        --initial-status "3. TMA-Pending review" --reviewer subinoyroy \
        --output ./report/output_all_inv-vsc-cmn-subinoyroy.xlsx

Auth: uses the existing .env file with:
    export CONFLUENCE_URL=https://your-site.atlassian.net
    export CONFLUENCE_EMAIL=you@example.com
    export CONFLUENCE_API_TOKEN=your_api_token
"""

import argparse
import os
import re
import sys
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path

import requests
from dotenv import load_dotenv
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

load_dotenv()

JIRA_URL = os.getenv("CONFLUENCE_URL", "").rstrip("/")
JIRA_EMAIL = os.getenv("CONFLUENCE_EMAIL", "")
JIRA_API_TOKEN = os.getenv("CONFLUENCE_API_TOKEN", "")

MODULE_FIELD = "customfield_11402"
CONFLUENCE_DR_DOC_FIELD = "customfield_12062"

COMMENT_WINDOW_MINUTES = (
    15  # ±window around a transition timestamp for comment counting
)

# Statuses where red coloring and comment counts apply (for the reviewer)
COMMENT_COUNT_STATUSES = {
    "5. CFG-Revising from TMA feedback",
    "2. CFG-Create DR Doc.",
}

REVISION_STATUSES = {
    "5. CFG-Revising from TMA feedback",
    "9.1 Bypass (Batch, Interface)",
    "2. CFG-Create DR Doc.",
    "1. CFG-Drafting",
    "7. CFG-Revising from TMT feedback",
}


def parse_iso(ts: str) -> datetime:
    """Parse an ISO timestamp into a timezone-aware datetime (handles Z, +HHMM, and +HH:MM offsets)."""
    ts = ts.replace("Z", "+00:00")
    return datetime.fromisoformat(re.sub(r"([+-])(\d{2})(\d{2})$", r"\1\2:\3", ts))


def get_auth():
    if not all([JIRA_URL, JIRA_EMAIL, JIRA_API_TOKEN]):
        print(
            "ERROR: Missing CONFLUENCE_URL, CONFLUENCE_EMAIL, or CONFLUENCE_API_TOKEN in .env"
        )
        sys.exit(1)
    return (JIRA_EMAIL, JIRA_API_TOKEN)


def fetch_tickets_via_jql(jql: str) -> list[dict]:
    """Fetch all ticket keys and summaries matching a JQL query (handles pagination)."""
    auth = get_auth()
    tickets = []
    next_page_token = None

    while True:
        body = {
            "jql": jql,
            "fields": ["summary", MODULE_FIELD, CONFLUENCE_DR_DOC_FIELD],
            "maxResults": 100,
        }
        if next_page_token:
            body["nextPageToken"] = next_page_token

        resp = requests.post(
            f"{JIRA_URL}/rest/api/3/search/jql",
            auth=auth,
            json=body,
        )
        resp.raise_for_status()
        data = resp.json()
        issues = data.get("issues", [])
        for issue in issues:
            module_raw = issue["fields"].get(MODULE_FIELD)
            tickets.append(
                {
                    "key": issue["key"],
                    "summary": issue["fields"].get("summary", ""),
                    "module": module_raw.get("value", "")
                    if isinstance(module_raw, dict)
                    else "",
                    "confluence_page": issue["fields"].get(CONFLUENCE_DR_DOC_FIELD)
                    or "",
                }
            )
        next_page_token = data.get("nextPageToken")
        if not issues or not next_page_token:
            break

    return tickets


def fetch_confluence_page_comments(
    confluence_page_url: str, reviewer: str
) -> list[str]:
    """
    Return sorted list of ISO timestamps for comments made by reviewer
    on the Confluence DR Doc page linked to the ticket.
    Fetches both global (footer) and inline comments and deduplicates by ID.
    Returns empty list if no page URL is set.
    """
    if not confluence_page_url:
        return []

    # Try direct page ID from URL (handles /pages/{id}/... and /pages/edit-v2/{id})
    # then fall back to following a redirect for short URLs (/wiki/x/...)
    match = re.search(r"/pages/(?:edit-v2/)?(\d+)", confluence_page_url)
    if not match:
        try:
            r = requests.get(confluence_page_url, auth=get_auth(), allow_redirects=True)
            match = re.search(r"/pages/(\d+)", r.url)
        except Exception:
            pass
    if not match:
        return []
    page_id = match.group(1)

    auth = get_auth()
    seen_ids: set[str] = set()
    timestamps = []

    for comment_type in ("global", "inline"):
        start = 0
        limit = 100
        while True:
            resp = requests.get(
                f"{JIRA_URL}/wiki/rest/api/content/{page_id}/child/comment",
                auth=auth,
                params={
                    "expand": "version",
                    "start": start,
                    "limit": limit,
                    "type": comment_type,
                },
            )
            resp.raise_for_status()
            data = resp.json()
            batch = data.get("results", [])
            for c in batch:
                cid = c.get("id", "")
                if cid in seen_ids:
                    continue
                seen_ids.add(cid)
                author = c.get("version", {}).get("by", {}).get("displayName", "")
                if author.lower() == reviewer.lower():
                    timestamps.append(c["version"]["when"])
            start += len(batch)
            if start >= data.get("size", 0) or not batch:
                break

    return sorted(timestamps)


def fetch_changelog(ticket_key: str) -> list[dict]:
    """Fetch the full changelog for a ticket (handles pagination)."""
    auth = get_auth()
    histories = []
    start_at = 0
    max_results = 100

    while True:
        resp = requests.get(
            f"{JIRA_URL}/rest/api/3/issue/{ticket_key}/changelog",
            auth=auth,
            params={"startAt": start_at, "maxResults": max_results},
        )
        resp.raise_for_status()
        data = resp.json()
        batch = data.get("values", [])
        histories.extend(batch)
        start_at += len(batch)
        if start_at >= data.get("total", 0) or not batch:
            break

    return sorted(histories, key=lambda h: h["created"])


def collect_transitions_after_initial(
    histories: list[dict], initial_status: str
) -> list[dict]:
    """
    Return an ordered list of status transitions starting from (and including)
    the first time initial_status was reached.
    Each entry: {status, date (YYYY-MM-DD), author}
    """
    transitions = []
    tracking = False

    for history in histories:
        for item in history.get("items", []):
            if item.get("field") != "status":
                continue
            to_status = item.get("toString", "")
            if not tracking:
                if to_status == initial_status:
                    tracking = True
            if tracking:
                author = history.get("author", {}).get("displayName", "")
                transitions.append(
                    {
                        "status": to_status,
                        "date": history["created"][:10],
                        "timestamp": history["created"],
                        "author": author,
                    }
                )

    return transitions


def count_statuses_after_initial(
    histories: list[dict], initial_status: str
) -> tuple[bool, dict[str, int]]:
    """
    Scan changelog entries in chronological order.
    Once initial_status is first reached, count how many times each
    subsequent status (including the initial itself on revisits) is entered.

    Returns (found, counts) where found=True if initial_status was ever reached.
    """
    counts: dict[str, int] = defaultdict(int)
    tracking = False

    for history in histories:
        for item in history.get("items", []):
            if item.get("field") != "status":
                continue
            to_status = item.get("toString", "")
            if not tracking:
                if to_status == initial_status:
                    tracking = True
                    counts[to_status] += 1
            else:
                counts[to_status] += 1

    return tracking, dict(counts)


def write_excel(
    results: list[dict], initial_status: str, reviewer: str, output_path: str
):
    """Write results to an Excel file."""
    # Collect all unique statuses across all tickets (preserving first-seen order)
    all_statuses: list[str] = []
    seen: set[str] = set()
    for row in results:
        for status in row["counts"]:
            if status not in seen:
                all_statuses.append(status)
                seen.add(status)

    wb = Workbook()
    ws = wb.active
    assert ws is not None
    ws.title = "Status Transitions"

    header_fill = PatternFill("solid", fgColor="1F4E79")
    initial_fill = PatternFill("solid", fgColor="2E75B6")
    header_font = Font(bold=True, color="FFFFFF")
    center = Alignment(horizontal="center", vertical="center")

    found_header = f"Initial Status Found? ({initial_status})"
    link_font = Font(color="0563C1", underline="single")

    # Header row: Ticket Key | Summary | History Link | Module | Latest Status | Total Count of Revision | Initial Status Found? | <statuses...>
    headers = [
        "Ticket Key",
        "Summary",
        "History Link",
        "Module",
        "Latest Status",
        "Total Count of Revision",
        found_header,
    ] + all_statuses
    for col_idx, header in enumerate(headers, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.alignment = center
        if header == initial_status:
            cell.fill = initial_fill
        else:
            cell.fill = header_fill

    # Data rows
    for row_idx, row in enumerate(results, start=2):
        ws.cell(row=row_idx, column=1, value=row["key"])
        ws.cell(row=row_idx, column=2, value=row["summary"])

        # History link column
        history_url = f"{JIRA_URL}/browse/{row['key']}?page=com.atlassian.jira.plugin.system.issuetabpanels:changelog-tabpanel"
        link_cell = ws.cell(row=row_idx, column=3, value="History")
        link_cell.hyperlink = history_url
        link_cell.font = link_font
        link_cell.alignment = center

        ws.cell(row=row_idx, column=4, value=row.get("module", "") or "")
        ws.cell(row=row_idx, column=5, value=row.get("latest_status", "") or "")
        revision_cell = ws.cell(
            row=row_idx, column=6, value=row.get("total_revision", 0) or ""
        )
        revision_cell.alignment = center

        found_cell = ws.cell(
            row=row_idx, column=7, value="Yes" if row["found"] else "No"
        )
        found_cell.alignment = center

        for col_offset, status in enumerate(all_statuses):
            count = row["counts"].get(status, 0)
            cell = ws.cell(
                row=row_idx, column=8 + col_offset, value=count if count > 0 else ""
            )
            cell.alignment = center

    # Auto-fit column widths
    for col_idx, header in enumerate(headers, start=1):
        col_letter = get_column_letter(col_idx)
        max_len = len(header)
        for row_idx in range(2, len(results) + 2):
            val = ws.cell(row=row_idx, column=col_idx).value
            if val:
                max_len = max(max_len, len(str(val)))
        ws.column_dimensions[col_letter].width = min(max_len + 4, 50)

    # Freeze header row
    ws.freeze_panes = "A2"

    # --- Sheet 2: Change Timeline ---
    ws2 = wb.create_sheet("Change Timeline")

    max_changes = max((len(r["transitions"]) for r in results), default=0)
    change_headers = [f"Change {i + 1}" for i in range(max_changes)]
    fixed_headers = ["Ticket Key", "Summary", "History Link", "Module"]
    all_headers2 = fixed_headers + change_headers

    red_fill = PatternFill("solid", fgColor="FF0000")
    red_font = Font(bold=True, color="FFFFFF")
    orange_fill = PatternFill("solid", fgColor="FFA500")
    orange_font = Font(bold=True, color="000000")
    pink_fill = PatternFill("solid", fgColor="FF69B4")
    pink_font = Font(bold=True, color="000000")
    grey_fill = PatternFill("solid", fgColor="D9D9D9")
    default_font = Font(bold=False, color="000000")

    # Status-based color map: status name -> (fill, font)
    status_colors = {
        "7. CFG-Revising from TMT feedback": (
            PatternFill("solid", fgColor="FA8072"),
            Font(bold=True, color="000000"),
        ),
        "9. Review completed": (
            PatternFill("solid", fgColor="90EE90"),
            Font(bold=True, color="000000"),
        ),
        "10. Waiting for Sign-off": (
            PatternFill("solid", fgColor="006400"),
            Font(bold=True, color="FFFFFF"),
        ),
        "11. Completed with sign-off": (
            PatternFill("solid", fgColor="0000FF"),
            Font(bold=True, color="FFFFFF"),
        ),
    }

    for col_idx, header in enumerate(all_headers2, start=1):
        cell = ws2.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.alignment = center
        cell.fill = header_fill

    for row_idx, row in enumerate(results, start=2):
        ws2.cell(row=row_idx, column=1, value=row["key"])
        ws2.cell(row=row_idx, column=2, value=row["summary"])

        history_url = f"{JIRA_URL}/browse/{row['key']}?page=com.atlassian.jira.plugin.system.issuetabpanels:changelog-tabpanel"
        lc = ws2.cell(row=row_idx, column=3, value="History")
        lc.hyperlink = history_url
        lc.font = link_font
        lc.alignment = center

        ws2.cell(row=row_idx, column=4, value=row.get("module", "") or "")

        seen_tma_pending = False
        prev_cumulative = 0
        reviewer_comments = row.get("reviewer_comments", [])
        for col_offset, transition in enumerate(row["transitions"]):
            is_red_cell = (
                transition["author"].lower() == reviewer.lower()
                and transition["status"] in COMMENT_COUNT_STATUSES
            )

            cell_lines = [
                transition["status"],
                transition["date"],
                transition["author"],
            ]

            if is_red_cell:
                window_end = parse_iso(transition["timestamp"]) + timedelta(
                    minutes=COMMENT_WINDOW_MINUTES
                )
                cumulative = sum(
                    1 for ts in reviewer_comments if parse_iso(ts) <= window_end
                )
                new_count = cumulative - prev_cumulative
                cell_lines.append(f"Comments: {cumulative} | New: {new_count}")
                prev_cumulative = cumulative

            cell = ws2.cell(
                row=row_idx,
                column=5 + col_offset,
                value="\n".join(cell_lines),
            )
            cell.alignment = Alignment(
                wrap_text=True, horizontal="center", vertical="top"
            )
            if transition["status"] == "3. TMA-Pending review" and not seen_tma_pending:
                seen_tma_pending = True
                cell.fill = pink_fill
                cell.font = pink_font
            elif transition["status"] in status_colors:
                cell.fill, cell.font = status_colors[transition["status"]]
            elif is_red_cell:
                cell.fill = red_fill
                cell.font = red_font
            elif (
                transition["author"].lower() == reviewer.lower()
                and transition["status"] == "6. TMT-Ready to review"
            ):
                cell.fill = orange_fill
                cell.font = orange_font
            else:
                cell.fill = grey_fill
                cell.font = default_font

    # Column widths for sheet 2
    ws2.column_dimensions["A"].width = 14
    ws2.column_dimensions["B"].width = 50
    ws2.column_dimensions["C"].width = 14
    ws2.column_dimensions["D"].width = 12
    for i in range(max_changes):
        col_letter = get_column_letter(5 + i)
        ws2.column_dimensions[col_letter].width = 30

    ws2.freeze_panes = "A2"

    wb.save(output_path)
    print(f"Saved: {output_path}")


def main():
    parser = argparse.ArgumentParser(
        description="Track Jira status transitions after an initial status."
    )
    source = parser.add_mutually_exclusive_group()
    source.add_argument("--jql", help="JQL query to fetch tickets automatically.")
    source.add_argument(
        "--tickets", help="Comma-separated list of ticket keys (e.g. DM-2052,DM-2053)."
    )
    parser.add_argument(
        "--initial-status",
        required=True,
        help="The status name to start counting from.",
    )
    parser.add_argument(
        "--reviewer",
        required=True,
        help="Display name of the reviewer to track (e.g. 'Reviewer Name').",
    )
    parser.add_argument(
        "--output", default="status_transitions.xlsx", help="Output Excel file path."
    )
    args = parser.parse_args()

    if not args.jql and not args.tickets:
        parser.error("Provide either --jql or --tickets.")

    # Resolve ticket list
    if args.tickets:
        keys = [k.strip() for k in args.tickets.split(",") if k.strip()]
        tickets = [
            {"key": k, "summary": "", "module": "", "confluence_page": ""} for k in keys
        ]
        auth = get_auth()
        print(f"Fetching summaries for {len(tickets)} ticket(s)...")
        for t in tickets:
            try:
                resp = requests.get(
                    f"{JIRA_URL}/rest/api/3/issue/{t['key']}",
                    auth=auth,
                    params={
                        "fields": f"summary,{MODULE_FIELD},{CONFLUENCE_DR_DOC_FIELD}"
                    },
                )
                resp.raise_for_status()
                fields = resp.json()["fields"]
                t["summary"] = fields.get("summary", "")
                module_raw = fields.get(MODULE_FIELD)
                t["module"] = (
                    module_raw.get("value", "") if isinstance(module_raw, dict) else ""
                )
                t["confluence_page"] = fields.get(CONFLUENCE_DR_DOC_FIELD) or ""
            except requests.HTTPError as e:
                print(f"  Warning: could not fetch {t['key']}: {e}")
    else:
        print(f"Fetching tickets via JQL: {args.jql}")
        tickets = fetch_tickets_via_jql(args.jql)
        print(f"Found {len(tickets)} ticket(s).")

    if not tickets:
        print("No tickets to process.")
        sys.exit(0)

    # Process each ticket
    results = []
    for i, ticket in enumerate(tickets, start=1):
        key = ticket["key"]
        print(f"[{i}/{len(tickets)}] Processing {key}...")
        try:
            histories = fetch_changelog(key)
            found, counts = count_statuses_after_initial(histories, args.initial_status)
            transitions = collect_transitions_after_initial(
                histories, args.initial_status
            )

            # Latest status: last status transition in the full changelog
            latest_status = ""
            for h in reversed(histories):
                status_item = next(
                    (i for i in h.get("items", []) if i.get("field") == "status"), None
                )
                if status_item:
                    latest_status = status_item.get("toString", "")
                    break

            # Total revision count: sum of revision statuses, skipping first hit of initial status
            total_revision = sum(
                counts.get(s, 0) - (1 if s == args.initial_status else 0)
                for s in REVISION_STATUSES
            )

            reviewer_comments = fetch_confluence_page_comments(
                ticket.get("confluence_page", ""), args.reviewer
            )
            results.append(
                {
                    "key": key,
                    "summary": ticket["summary"],
                    "module": ticket.get("module", ""),
                    "latest_status": latest_status,
                    "total_revision": total_revision,
                    "found": found,
                    "counts": counts,
                    "transitions": transitions,
                    "reviewer_comments": reviewer_comments,
                }
            )
            if not found:
                print(
                    f"  Warning: initial status '{args.initial_status}' never reached in {key}"
                )
        except requests.HTTPError as e:
            print(f"  Error fetching changelog for {key}: {e}")
            results.append(
                {
                    "key": key,
                    "summary": ticket["summary"],
                    "module": ticket.get("module", ""),
                    "latest_status": "",
                    "total_revision": 0,
                    "found": False,
                    "counts": {},
                    "transitions": [],
                    "reviewer_comments": [],
                }
            )

    # Insert datetime suffix before the file extension
    p = Path(args.output)
    timestamp = datetime.now().strftime("%Y%m%d%H%M%S")
    output_path = str(p.with_stem(f"{p.stem}_{timestamp}"))
    write_excel(results, args.initial_status, args.reviewer, output_path)

    # Print summary to console
    print(f"\n{'Ticket':<12} {'Found':<8} Status counts")
    print("-" * 60)
    for row in results:
        count_str = ", ".join(f"{s}: {c}" for s, c in row["counts"].items())
        print(f"{row['key']:<12} {'Yes' if row['found'] else 'No':<8} {count_str}")


if __name__ == "__main__":
    main()
