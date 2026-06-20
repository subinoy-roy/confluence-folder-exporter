"""
Download all page contents from a Confluence folder.

Fetches every page under the given folder (recursively via ancestor CQL),
and saves each page as an HTML file. Optionally also downloads attachments.

Usage:
    python export_confluence_folder.py --folder-id 640024606
    python export_confluence_folder.py --url "https://tdem.atlassian.net/wiki/spaces/DM/folder/640024606"
    python export_confluence_folder.py --folder-id 640024606 --with-attachments
    python export_confluence_folder.py --folder-id 640024606 --with-attachments --file-types xlsx png
    python export_confluence_folder.py --folder-id 640024606 --format markdown
    python export_confluence_folder.py --folder-id 640024606 --format word

Authentication:
    Set environment variables (or use CLI flags):
        CONFLUENCE_URL        e.g. https://tdem.atlassian.net
        CONFLUENCE_EMAIL      Your Atlassian account email
        CONFLUENCE_API_TOKEN  From https://id.atlassian.com/manage-profile/security/api-tokens
"""

import argparse
import os
import re
import sys
from pathlib import Path
from xml.etree import ElementTree

import requests
from requests.auth import HTTPBasicAuth

import io

import dotenv
dotenv.load_dotenv()

# Windows consoles default to cp1252; page titles may contain non-Latin chars.
if isinstance(sys.stdout, io.TextIOWrapper):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")
if isinstance(sys.stderr, io.TextIOWrapper):
    sys.stderr.reconfigure(encoding="utf-8", errors="replace")

PAGE_LIMIT = 50


def _long_path(path: Path) -> Path:
    """On Windows, prepend \\?\\ so paths beyond MAX_PATH (260 chars) work."""
    if sys.platform != "win32":
        return path
    s = str(path.resolve())
    return Path(s if s.startswith("\\\\?\\") else "\\\\?\\" + s)


def _display_path(path: Path) -> Path:
    """Strip \\?\\ prefix for human-readable display."""
    s = str(path)
    return Path(s[4:]) if s.startswith("\\\\?\\") else path


def get_env(name: str, flag_value: str | None) -> str:
    value = flag_value or os.environ.get(name, "")
    if not value:
        sys.exit(f"Error: {name} is required. Set it as an env var or pass the corresponding flag.")
    return value


def extract_folder_id_from_url(url: str) -> str:
    match = re.search(r"/folder/(\d+)", url)
    if not match:
        sys.exit(f"Error: Could not extract folder ID from URL: {url}")
    return match.group(1)


_WINDOWS_RESERVED = re.compile(
    r"^(CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(\.|$)", re.IGNORECASE
)
_MAX_SEGMENT = 80  # conservative limit per path segment on Windows


def safe_filename(title: str, max_len: int = _MAX_SEGMENT) -> str:
    """Return a Windows-safe filename segment derived from *title*."""
    name = re.sub(r'[\\/*?:"<>|]', "_", title)
    name = name.replace(" ", "_")
    name = name.strip("._")  # Windows rejects trailing dots and spaces
    if _WINDOWS_RESERVED.match(name):
        name = "_" + name
    # Truncate, keeping whole words where possible
    if len(name) > max_len:
        name = name[:max_len].rstrip(". ")
    return name or "_"


def build_page_dir(page: dict, folder_id: str, root_dir: Path) -> Path:
    """
    Derive the output directory for a page by walking its ancestor list.

    Confluence returns ancestors ordered from the space root down to the
    immediate parent.  We find the target folder in that list and treat
    everything after it as subdirectory segments, mirroring the hierarchy.

    Example — folder "DM Screens" contains "Vehicle Status" which contains
    "Delivery Monitoring":
        ancestors = [..., {id: folder_id, title: "DM Screens"},
                          {id: "999", title: "Vehicle Status"}]
        → root_dir / "Vehicle Status" / "Delivery Monitoring" /
              Delivery Monitoring.html
              report.xlsx
    """
    ancestors = page.get("ancestors", [])
    folder_index = next(
        (i for i, a in enumerate(ancestors) if a["id"] == folder_id),
        None,
    )
    sub_ancestors = ancestors[folder_index + 1:] if folder_index is not None else []

    path = root_dir
    for ancestor in sub_ancestors:
        path = path / safe_filename(ancestor["title"])
    # Each page gets its own folder
    return path / safe_filename(page["title"])


# ---------------------------------------------------------------------------
# Page listing
# ---------------------------------------------------------------------------

def list_pages_in_folder(base_url: str, auth: HTTPBasicAuth, folder_id: str) -> list[dict]:
    """Return all pages that are descendants of folder_id."""
    pages: list[dict] = []
    url = f"{base_url}/wiki/rest/api/content/search"
    params: dict = {
        "cql": f"ancestor = {folder_id} AND type = page ORDER BY title ASC",
        "limit": PAGE_LIMIT,
        "expand": "ancestors",
    }

    while url:
        resp = requests.get(url, auth=auth, params=params)
        resp.raise_for_status()
        data = resp.json()
        pages.extend(data.get("results", []))
        links = data.get("_links", {})
        next_link = links.get("next")
        link_base = links.get("base", base_url)
        url = f"{link_base}{next_link}" if next_link else None
        params = {}

    return pages


# ---------------------------------------------------------------------------
# Folder tree
# ---------------------------------------------------------------------------

def write_folder_tree(pages: list[dict], folder_dir: Path) -> Path:
    """Build a tree.md showing the page hierarchy under folder_id."""
    titles: dict[str, str] = {}
    children: dict[str, list[str]] = {}
    roots: list[str] = []

    pages_ids = {page["id"] for page in pages}

    for page in pages:
        titles[page["id"]] = page["title"]

    for page in pages:
        page_id   = page["id"]
        ancestors = page.get("ancestors", [])
        # Nearest ancestor that is itself a fetched page (skips folders, space root, etc.)
        parent = next(
            (a for a in reversed(ancestors) if a["id"] in pages_ids),
            None,
        )
        if parent is None:
            roots.append(page_id)
        else:
            children.setdefault(parent["id"], []).append(page_id)

    lines: list[str] = ["# Folder Tree\n", "```"]

    def render(node_ids: list[str], prefix: str = "") -> None:
        sorted_ids = sorted(node_ids, key=lambda nid: titles.get(nid, "").lower())
        for i, node_id in enumerate(sorted_ids):
            is_last = i == len(sorted_ids) - 1
            connector = "└── " if is_last else "├── "
            lines.append(f"{prefix}{connector}{titles.get(node_id, node_id)}")
            child_ids = children.get(node_id, [])
            if child_ids:
                render(child_ids, prefix + ("    " if is_last else "│   "))

    render(roots)
    lines.append("```")

    dest = folder_dir / "tree.md"
    folder_dir.mkdir(parents=True, exist_ok=True)
    dest.write_text("\n".join(lines) + "\n", encoding="utf-8")
    return dest


# ---------------------------------------------------------------------------
# Page content download
# ---------------------------------------------------------------------------

def fetch_page_html(base_url: str, auth: HTTPBasicAuth, page_id: str) -> str:
    resp = requests.get(
        f"{base_url}/wiki/rest/api/content/{page_id}",
        auth=auth,
        params={"expand": "body.export_view"},
    )
    resp.raise_for_status()
    return resp.json().get("body", {}).get("export_view", {}).get("value", "")


def fetch_page_word(base_url: str, auth: HTTPBasicAuth, page_id: str) -> bytes:
    """Return raw .doc bytes from Confluence's built-in Word export endpoint."""
    resp = requests.get(
        f"{base_url}/wiki/exportword",
        auth=auth,
        params={"pageId": page_id},
    )
    resp.raise_for_status()
    return resp.content


def fetch_page_markdown(base_url: str, auth: HTTPBasicAuth, page_id: str) -> str:
    """Return a plain-text approximation by stripping HTML tags from export view."""
    html = fetch_page_html(base_url, auth, page_id)
    # Strip tags; a full HTML→Markdown converter would need an extra dependency
    text = re.sub(r"<[^>]+>", "", html)
    text = re.sub(r"\n{3,}", "\n\n", text)
    return text.strip()


def save_page(base_url: str, auth: HTTPBasicAuth, page: dict, page_dir: Path, fmt: str) -> Path:
    page_id   = page["id"]
    title     = page["title"]
    ext_map   = {"html": "html", "markdown": "md", "word": "doc"}
    dest_file = page_dir / f"{safe_filename(title)}.{ext_map[fmt]}"

    page_dir.mkdir(parents=True, exist_ok=True)

    if fmt == "html":
        content = fetch_page_html(base_url, auth, page_id)
        content = (
            f"<!DOCTYPE html><html><head><meta charset='utf-8'>"
            f"<title>{title}</title></head><body>\n{content}\n</body></html>"
        )
        dest_file.write_text(content, encoding="utf-8")
    elif fmt == "markdown":
        dest_file.write_text(fetch_page_markdown(base_url, auth, page_id), encoding="utf-8")
    else:  # word
        dest_file.write_bytes(fetch_page_word(base_url, auth, page_id))

    return dest_file


# ---------------------------------------------------------------------------
# Attachment download (reuses logic from download_attachments.py)
# ---------------------------------------------------------------------------

def get_referenced_filenames(base_url: str, auth: HTTPBasicAuth, page_id: str) -> set[str]:
    resp = requests.get(
        f"{base_url}/wiki/rest/api/content/{page_id}",
        auth=auth,
        params={"expand": "body.storage"},
    )
    resp.raise_for_status()
    storage_body = resp.json().get("body", {}).get("storage", {}).get("value", "")

    wrapped = (
        "<root xmlns:ri='https://www.atlassian.com/schema/confluence/4/ri/' "
        "xmlns:ac='https://www.atlassian.com/schema/confluence/4/ac/'>"
        f"{storage_body}</root>"
    )
    try:
        root = ElementTree.fromstring(wrapped)
    except ElementTree.ParseError:
        return set(re.findall(r'ri:filename="([^"]+)"', storage_body))

    ri_attachment = "{https://www.atlassian.com/schema/confluence/4/ri/}attachment"
    ri_filename   = "{https://www.atlassian.com/schema/confluence/4/ri/}filename"
    return {name for el in root.iter(ri_attachment) if (name := el.get(ri_filename)) is not None}


def list_attachments(base_url: str, auth: HTTPBasicAuth, page_id: str) -> list[dict]:
    attachments: list[dict] = []
    url    = f"{base_url}/wiki/rest/api/content/{page_id}/child/attachment"
    params: dict = {"limit": 100, "start": 0, "expand": "version"}

    while url:
        resp = requests.get(url, auth=auth, params=params)
        resp.raise_for_status()
        data = resp.json()
        attachments.extend(data.get("results", []))
        links = data.get("_links", {})
        next_link = links.get("next")
        link_base = links.get("base", base_url)
        url    = f"{link_base}{next_link}" if next_link else None
        params = {}

    return attachments


def safe_attachment_name(title: str) -> str:
    """Like safe_filename but preserves the file extension when truncating."""
    stem = Path(title).stem
    suffix = Path(title).suffix  # e.g. ".xlsx"
    safe_stem = safe_filename(stem, max_len=_MAX_SEGMENT - len(suffix))
    return safe_stem + suffix


def download_attachment(base_url: str, auth: HTTPBasicAuth, attachment: dict, dest_dir: Path) -> Path:
    title         = attachment["title"]
    download_path = attachment["_links"]["download"]
    download_url  = f"{base_url}/wiki{download_path}"

    dest_dir.mkdir(parents=True, exist_ok=True)
    dest_file = dest_dir / safe_attachment_name(title)

    if dest_file.exists():
        stem, suffix, counter = dest_file.stem, dest_file.suffix, 1
        while dest_file.exists():
            dest_file = dest_dir / f"{stem}_{counter}{suffix}"
            counter  += 1

    with requests.get(download_url, auth=auth, stream=True) as resp:
        resp.raise_for_status()
        with open(dest_file, "wb") as f:
            for chunk in resp.iter_content(chunk_size=8192):
                f.write(chunk)

    return dest_file


def download_page_attachments(
    base_url: str,
    auth: HTTPBasicAuth,
    page: dict,
    page_dir: Path,
    extensions: set[str] | None,
    verbose: bool = False,
) -> int:
    """Download attachments for *page*. Returns count of saved files."""
    page_id    = page["id"]
    referenced = get_referenced_filenames(base_url, auth, page_id)
    all_atts   = list_attachments(base_url, auth, page_id)
    attachments = [
        a for a in all_atts
        if a["title"] in referenced
        and (extensions is None or Path(a["title"]).suffix.lower() in extensions)
    ]

    saved_count = 0
    for att in attachments:
        if verbose:
            print(f"      Attachment: {att['title']} ... ", end="", flush=True)
        try:
            saved = download_attachment(base_url, auth, att, page_dir)
            saved_count += 1
            if verbose:
                print(f"saved to {saved}")
        except requests.HTTPError as e:
            print(f"\n  Attachment FAILED: {att['title']} ({e})")
    return saved_count


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    parser = argparse.ArgumentParser(description="Download all page content from a Confluence folder.")
    parser.add_argument("--folder-id", metavar="ID", help="Confluence folder ID")
    parser.add_argument("--url",       metavar="URL", help="Confluence folder URL")
    parser.add_argument("--base-url",  metavar="URL", help="Confluence base URL (or CONFLUENCE_URL)")
    parser.add_argument("--email",     metavar="EMAIL", help="Atlassian email (or CONFLUENCE_EMAIL)")
    parser.add_argument("--token",     metavar="TOKEN", help="Atlassian API token (or CONFLUENCE_API_TOKEN)")
    parser.add_argument("--output-dir", metavar="DIR", default=".", help="Output directory (default: current dir)")
    parser.add_argument("--format",    choices=["html", "markdown", "word"], default="html", help="Page save format (default: html)")
    parser.add_argument("--with-attachments", action="store_true", help="Also download visible attachments from each page")
    parser.add_argument("--file-types", nargs="+", metavar="EXT", help="Attachment file types to download, e.g. xlsx png (requires --with-attachments)")
    parser.add_argument("--verbose", action="store_true", help="Print full paths and attachment details (default: progress only)")
    args = parser.parse_args()

    if not args.folder_id and not args.url:
        parser.error("Provide --folder-id or --url.")

    base_url = get_env("CONFLUENCE_URL", args.base_url).rstrip("/")
    email    = get_env("CONFLUENCE_EMAIL", args.email)
    token    = get_env("CONFLUENCE_API_TOKEN", args.token)
    auth     = HTTPBasicAuth(email, token)
    output   = _long_path(Path(args.output_dir))

    folder_id  = args.folder_id or extract_folder_id_from_url(args.url)
    extensions = {f".{e.lstrip('.')}" .lower() for e in args.file_types} if args.file_types else None

    verbose = args.verbose

    print(f"Fetching pages in folder {folder_id} ...")
    pages = list_pages_in_folder(base_url, auth, folder_id)
    total = len(pages)
    print(f"Found {total} page(s).\n")

    folder_dir = output / f"folder_{folder_id}"

    tree_file = write_folder_tree(pages, folder_dir)
    if verbose:
        print(f"Folder tree written to {tree_file}\n")

    width = len(str(total))
    for i, page in enumerate(pages, 1):
        title    = page["title"]
        page_dir = build_page_dir(page, folder_id, folder_dir)

        if verbose:
            print(f"[{i:{width}}/{total}] {title}")
            print(f"  -> {_display_path(page_dir).relative_to(_display_path(output))}")
        else:
            label = title if len(title) <= 60 else title[:57] + "..."
            print(f"\r[{i:{width}}/{total}] {label:<60}", end="", flush=True)

        try:
            saved = save_page(base_url, auth, page, page_dir, args.format)
            if verbose:
                print(f"  Content saved to {saved}")
        except requests.HTTPError as e:
            print(f"\n  Content FAILED: {title} ({e})")
            continue

        if args.with_attachments:
            n = download_page_attachments(
                base_url, auth, page, page_dir, extensions, verbose=verbose
            )
            if not verbose and n:
                print(f" [{n} attachment{'s' if n != 1 else ''}]", end="", flush=True)

    if not verbose:
        print()  # newline after the final \r line
    print("Done.")


if __name__ == "__main__":
    main()
