"""
Download all attachments from one or more Confluence pages.

Usage:
    python download_attachments.py --page-id 1618608129
    python download_attachments.py --page-id 1618608129 123456789
    python download_attachments.py --url https://tdem.atlassian.net/wiki/spaces/DM/pages/1618608129/...

Authentication:
    Set environment variables or pass via CLI flags:
        CONFLUENCE_URL      Base URL, e.g. https://tdem.atlassian.net
        CONFLUENCE_EMAIL    Your Atlassian account email
        CONFLUENCE_API_TOKEN  API token from https://id.atlassian.com/manage-profile/security/api-tokens
"""

import argparse
import os
import re
import sys
from pathlib import Path
from urllib.parse import urlparse
from xml.etree import ElementTree

import requests
from requests.auth import HTTPBasicAuth

import dotenv
dotenv.load_dotenv()


def get_env(name: str, flag_value: str | None) -> str:
    value = flag_value or os.environ.get(name, "")
    if not value:
        sys.exit(f"Error: {name} is required. Set it as an env var or pass the corresponding flag.")
    return value


def extract_page_id_from_url(url: str) -> str:
    match = re.search(r"/pages/(\d+)", url)
    if not match:
        sys.exit(f"Error: Could not extract page ID from URL: {url}")
    return match.group(1)


def get_referenced_filenames(base_url: str, auth: HTTPBasicAuth, page_id: str) -> set[str]:
    """Return filenames of attachments explicitly referenced in the page body."""
    resp = requests.get(
        f"{base_url}/wiki/rest/api/content/{page_id}",
        auth=auth,
        params={"expand": "body.storage"},
    )
    resp.raise_for_status()
    storage_body = resp.json().get("body", {}).get("storage", {}).get("value", "")

    # Confluence storage format uses <ri:attachment ri:filename="..."/> for all
    # inline images and file-link macros visible on the page.
    wrapped = f"<root xmlns:ri='https://www.atlassian.com/schema/confluence/4/ri/' xmlns:ac='https://www.atlassian.com/schema/confluence/4/ac/'>{storage_body}</root>"
    try:
        root = ElementTree.fromstring(wrapped)
    except ElementTree.ParseError:
        # Fall back to regex if the XML is malformed
        return set(re.findall(r'ri:filename="([^"]+)"', storage_body))

    ri_attachment = "{https://www.atlassian.com/schema/confluence/4/ri/}attachment"
    ri_filename   = "{https://www.atlassian.com/schema/confluence/4/ri/}filename"
    return {name for el in root.iter(ri_attachment) if (name := el.get(ri_filename)) is not None}


def list_attachments(base_url: str, auth: HTTPBasicAuth, page_id: str) -> list[dict]:
    attachments = []
    url = f"{base_url}/wiki/rest/api/content/{page_id}/child/attachment"
    params = {"limit": 100, "start": 0, "expand": "version"}

    while url:
        resp = requests.get(url, auth=auth, params=params)
        resp.raise_for_status()
        data = resp.json()
        attachments.extend(data.get("results", []))
        next_link = data.get("_links", {}).get("next")
        url = f"{base_url}{next_link}" if next_link else None
        params = {}

    return attachments


def download_attachment(base_url: str, auth: HTTPBasicAuth, attachment: dict, dest_dir: Path) -> Path:
    title = attachment["title"]
    download_path = attachment["_links"]["download"]
    download_url = f"{base_url}/wiki{download_path}"

    dest_dir.mkdir(parents=True, exist_ok=True)
    dest_file = dest_dir / title

    # Handle filename conflicts
    if dest_file.exists():
        stem = dest_file.stem
        suffix = dest_file.suffix
        counter = 1
        while dest_file.exists():
            dest_file = dest_dir / f"{stem}_{counter}{suffix}"
            counter += 1

    with requests.get(download_url, auth=auth, stream=True) as resp:
        resp.raise_for_status()
        with open(dest_file, "wb") as f:
            for chunk in resp.iter_content(chunk_size=8192):
                f.write(chunk)

    return dest_file


def process_page(base_url: str, auth: HTTPBasicAuth, page_id: str, output_dir: Path, extensions: set[str] | None = None) -> None:
    referenced = get_referenced_filenames(base_url, auth, page_id)

    # get_referenced_filenames already fetched the page; extract title from a
    # separate call so we keep the functions focused.
    resp = requests.get(f"{base_url}/wiki/rest/api/content/{page_id}", auth=auth)
    resp.raise_for_status()
    page_title = resp.json().get("title", page_id)
    safe_title = re.sub(r'[\\/*?:"<>|]', "_", page_title)

    print(f"\nPage: {page_title} (ID: {page_id})")

    all_attachments = list_attachments(base_url, auth, page_id)
    attachments = [
        a for a in all_attachments
        if a["title"] in referenced
        and (extensions is None or Path(a["title"]).suffix.lower() in extensions)
    ]

    if not attachments:
        print("  No visible attachments found on this page.")
        return

    print(f"  Found {len(attachments)} visible attachment(s) (skipped {len(all_attachments) - len(attachments)} unreferenced).")
    page_dir = output_dir / safe_title

    for att in attachments:
        print(f"  Downloading: {att['title']} ... ", end="", flush=True)
        try:
            saved_path = download_attachment(base_url, auth, att, page_dir)
            print(f"saved to {saved_path}")
        except requests.HTTPError as e:
            print(f"FAILED ({e})")


def main() -> None:
    parser = argparse.ArgumentParser(description="Download Confluence page attachments.")
    parser.add_argument("--page-id", nargs="+", metavar="ID", help="One or more Confluence page IDs")
    parser.add_argument("--url", nargs="+", metavar="URL", help="One or more Confluence page URLs")
    parser.add_argument("--base-url", metavar="URL", help="Confluence base URL (or set CONFLUENCE_URL)")
    parser.add_argument("--email", metavar="EMAIL", help="Atlassian account email (or set CONFLUENCE_EMAIL)")
    parser.add_argument("--token", metavar="TOKEN", help="Atlassian API token (or set CONFLUENCE_API_TOKEN)")
    parser.add_argument("--output-dir", metavar="DIR", default=".", help="Directory to save attachments (default: current dir)")
    parser.add_argument("--file-types", nargs="+", metavar="EXT", help="Only download these file types, e.g. --file-types xlsx xls png")
    args = parser.parse_args()

    if not args.page_id and not args.url:
        parser.error("Provide at least one --page-id or --url.")

    base_url   = get_env("CONFLUENCE_URL", args.base_url).rstrip("/")
    email      = get_env("CONFLUENCE_EMAIL", args.email)
    token      = get_env("CONFLUENCE_API_TOKEN", args.token)
    auth       = HTTPBasicAuth(email, token)
    output     = Path(args.output_dir)
    extensions = {f".{e.lstrip('.')}" .lower() for e in args.file_types} if args.file_types else None

    page_ids: list[str] = list(args.page_id or [])
    for u in args.url or []:
        page_ids.append(extract_page_id_from_url(u))

    for pid in page_ids:
        process_page(base_url, auth, pid, output, extensions)

    print("\nDone.")


if __name__ == "__main__":
    main()
