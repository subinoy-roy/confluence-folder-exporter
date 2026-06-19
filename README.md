# Confluence Folder Exporter

Two scripts for exporting content from Confluence Cloud via the REST API.

## Scripts

### `export_confluence_folder.py`

Exports all pages under a Confluence folder — recursively, preserving hierarchy — as HTML or Markdown files. Optionally downloads visible attachments from each page. Also writes a `tree.md` showing the full page hierarchy.

### `download_attachments.py`

Downloads visible attachments from one or more individual Confluence pages.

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

---

## Requirements

```bash
pip install requests python-dotenv
```
