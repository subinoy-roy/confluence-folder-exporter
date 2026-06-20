# Confluence Folder Exporter

Three scripts for exporting content and tracking status from Confluence Cloud and Jira via the REST API.

## Scripts

### `export_confluence_folder.py`

Exports all pages under a Confluence folder — recursively, preserving hierarchy — as HTML or Markdown files. Optionally downloads visible attachments from each page. Also writes a `tree.md` showing the full page hierarchy.

### `download_attachments.py`

Downloads visible attachments from one or more individual Confluence pages.

### `jira_status_tracker.py`

Tracks Jira status transitions for a set of tickets. Starting from a given initial status, it counts how many times each subsequent status was entered, records the full change timeline, and correlates reviewer comments on linked Confluence DR Doc pages. Results are exported to Excel with two sheets: **Status Transitions** (summary counts) and **Change Timeline** (per-ticket transition history with color coding).

---

## Authentication

Set these as environment variables (recommended: put them in a `.env` file):

```
CONFLUENCE_URL=https://your-domain.atlassian.net
CONFLUENCE_EMAIL=you@example.com
CONFLUENCE_API_TOKEN=your_api_token
```

Generate an API token at https://id.atlassian.com/manage-profile/security/api-tokens

Alternatively, pass them as CLI flags (`--base-url`, `--email`, `--token`).

---

## Usage

### Export an entire folder

```bash
# By folder ID
python export_confluence_folder.py --folder-id 640024606

# By folder URL
python export_confluence_folder.py --url "https://tdem.atlassian.net/wiki/spaces/DM/folder/640024606"

# Save as Markdown instead of HTML
python export_confluence_folder.py --folder-id 640024606 --format markdown

# Also download attachments referenced on each page
python export_confluence_folder.py --folder-id 640024606 --with-attachments

# Only download specific attachment types
python export_confluence_folder.py --folder-id 640024606 --with-attachments --file-types xlsx png

# Save output to a specific directory
python export_confluence_folder.py --folder-id 640024606 --output-dir ./export
```

Output is written to `folder_{id}/` under the output directory, mirroring the page hierarchy. A `tree.md` file is created at the root of the output folder.

### Download attachments from individual pages

```bash
# By page ID
python download_attachments.py --page-id 1618608129

# Multiple pages at once
python download_attachments.py --page-id 1618608129 123456789

# By page URL
python download_attachments.py --url "https://tdem.atlassian.net/wiki/spaces/DM/pages/1618608129/Page+Title"

# Only download specific file types
python download_attachments.py --page-id 1618608129 --file-types xlsx png pdf
```

Only attachments visibly referenced in the page body are downloaded (inline images, file-link macros). Unreferenced attachments are skipped.

### Track Jira status transitions

```bash
# By JQL query
python jira_status_tracker.py \
    --jql "project = DM AND issuetype = Doc" \
    --initial-status "2. CFG-Create DR Doc." \
    --reviewer "Reviewer Name" \
    --output results.xlsx

# By explicit ticket list
python jira_status_tracker.py \
    --tickets DM-2052,DM-2053 \
    --initial-status "2. CFG-Create DR Doc." \
    --reviewer "Reviewer Name" \
    --output results.xlsx
```

| Flag | Description |
|---|---|
| `--jql` | JQL query to select tickets (mutually exclusive with `--tickets`) |
| `--tickets` | Comma-separated ticket keys, e.g. `DM-2052,DM-2053` |
| `--initial-status` | Status name to start counting from |
| `--reviewer` | Display name of the reviewer whose transitions and comments are highlighted |
| `--output` | Output Excel file path (a `YYYYMMDDHHMMSS` timestamp is appended automatically) |

The output Excel file contains two sheets:

- **Status Transitions** — one row per ticket with counts of how many times each status was entered after the initial status, plus latest status and total revision count.
- **Change Timeline** — one row per ticket, with each status transition shown as a color-coded cell containing the status name, date, and author. Reviewer-triggered transitions in revision statuses are highlighted red and include cumulative and new comment counts from the linked Confluence DR Doc page.

---

## Requirements

```bash
pip install requests python-dotenv openpyxl
```
