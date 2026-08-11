"""
Download all attachments from one or more Jira issues.

Usage:
    python download_jira_attachments.py DM-19281
    python download_jira_attachments.py DM-19281 DM-19282 --output-dir ./downloads

Authentication:
    Set environment variables or pass via CLI flags:
        CONFLUENCE_URL         Base URL, e.g. https://xxxx.atlassian.net
        CONFLUENCE_EMAIL       Your Atlassian account email
        CONFLUENCE_API_TOKEN   API token from https://id.atlassian.com/manage-profile/security/api-tokens
"""

import argparse
import os
import sys
from pathlib import Path

import dotenv
import requests
from requests.auth import HTTPBasicAuth

dotenv.load_dotenv()


def get_env(name: str, flag_value: str | None) -> str:
    value = flag_value or os.environ.get(name, "")
    if not value:
        sys.exit(f"Error: {name} is required. Set it as an env var or pass the corresponding flag.")
    return value


def get_attachments(base_url: str, auth: HTTPBasicAuth, issue_key: str) -> list[dict]:
    resp = requests.get(
        f"{base_url}/rest/api/3/issue/{issue_key}",
        auth=auth,
        params={"fields": "attachment"},
    )
    resp.raise_for_status()
    return resp.json()["fields"].get("attachment", [])


def download_attachment(auth: HTTPBasicAuth, attachment: dict, dest_dir: Path) -> Path:
    filename = attachment["filename"]
    dest_dir.mkdir(parents=True, exist_ok=True)
    dest_file = dest_dir / filename

    if dest_file.exists():
        stem, suffix = dest_file.stem, dest_file.suffix
        counter = 1
        while dest_file.exists():
            dest_file = dest_dir / f"{stem}_{counter}{suffix}"
            counter += 1

    with requests.get(attachment["content"], auth=auth, stream=True) as resp:
        resp.raise_for_status()
        with open(dest_file, "wb") as f:
            for chunk in resp.iter_content(chunk_size=8192):
                f.write(chunk)

    return dest_file


def process_issue(base_url: str, auth: HTTPBasicAuth, issue_key: str, output_dir: Path) -> None:
    attachments = get_attachments(base_url, auth, issue_key)
    print(f"\nIssue: {issue_key}")

    if not attachments:
        print("  No attachments found on this issue.")
        return

    print(f"  Found {len(attachments)} attachment(s).")
    issue_dir = output_dir / issue_key

    for att in attachments:
        print(f"  Downloading: {att['filename']} ... ", end="", flush=True)
        try:
            saved_path = download_attachment(auth, att, issue_dir)
            print(f"saved to {saved_path}")
        except requests.HTTPError as e:
            print(f"FAILED ({e})")


def main() -> None:
    parser = argparse.ArgumentParser(description="Download Jira issue attachments.")
    parser.add_argument("issue_keys", nargs="+", metavar="KEY", help="One or more Jira issue keys, e.g. DM-19281")
    parser.add_argument("--base-url", metavar="URL", help="Jira base URL (or set CONFLUENCE_URL)")
    parser.add_argument("--email", metavar="EMAIL", help="Atlassian account email (or set CONFLUENCE_EMAIL)")
    parser.add_argument("--token", metavar="TOKEN", help="Atlassian API token (or set CONFLUENCE_API_TOKEN)")
    parser.add_argument("--output-dir", metavar="DIR", default=".", help="Directory to save attachments (default: current dir)")
    args = parser.parse_args()

    base_url = get_env("CONFLUENCE_URL", args.base_url).rstrip("/")
    email = get_env("CONFLUENCE_EMAIL", args.email)
    token = get_env("CONFLUENCE_API_TOKEN", args.token)
    auth = HTTPBasicAuth(email, token)
    output = Path(args.output_dir)

    for key in args.issue_keys:
        process_issue(base_url, auth, key, output)

    print("\nDone.")


if __name__ == "__main__":
    main()
