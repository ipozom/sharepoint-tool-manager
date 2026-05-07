from __future__ import annotations

import argparse
import json
from pathlib import Path

from .auth import AuthConfig, TokenProvider
from .errors import SharePointToolManagerError
from .sharepoint import GraphSharePointClient
from .workbook import WorkbookContract, extract_rows, validate_workbook


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sharepoint-tool-manager",
        description="Download and process SharePoint-hosted Excel workbooks.",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    fetch_parser = subparsers.add_parser("fetch", help="Download a workbook from SharePoint")
    fetch_parser.add_argument("--site-host", required=True, help="SharePoint host, for example contoso.sharepoint.com")
    fetch_parser.add_argument("--site-path", required=True, help="Site path, for example /sites/Finance")
    fetch_parser.add_argument("--drive-id", required=True, help="Drive identifier containing the workbook")
    fetch_parser.add_argument("--item-path", required=True, help="Drive-relative path to the workbook")
    fetch_parser.add_argument("--output", required=True, type=Path, help="Path to write the downloaded workbook")

    validate_parser = subparsers.add_parser("validate", help="Validate workbook structure")
    validate_parser.add_argument("--workbook", required=True, type=Path, help="Path to the local workbook")
    validate_parser.add_argument("--contract", required=True, type=Path, help="JSON contract file")

    extract_parser = subparsers.add_parser("extract", help="Extract worksheet rows to JSON")
    extract_parser.add_argument("--workbook", required=True, type=Path, help="Path to the local workbook")
    extract_parser.add_argument("--worksheet", required=True, help="Worksheet to read")
    extract_parser.add_argument("--output", type=Path, help="Optional path to write JSON output")

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        if args.command == "fetch":
            return _handle_fetch(args)
        if args.command == "validate":
            return _handle_validate(args)
        if args.command == "extract":
            return _handle_extract(args)
        parser.error(f"Unsupported command: {args.command}")
    except SharePointToolManagerError as exc:
        parser.exit(status=1, message=f"error: {exc}\n")
    return 0


def _handle_fetch(args: argparse.Namespace) -> int:
    auth_config = AuthConfig.from_env()
    token_provider = TokenProvider(auth_config)
    client = GraphSharePointClient(token_provider)
    site_id = client.resolve_site_id(site_host=args.site_host, site_path=args.site_path)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    client.download_drive_item(
        site_id=site_id,
        drive_id=args.drive_id,
        item_path=args.item_path,
        output_path=args.output,
    )
    print(f"Downloaded workbook to {args.output}")
    return 0


def _handle_validate(args: argparse.Namespace) -> int:
    contract = WorkbookContract.from_file(args.contract)
    result = validate_workbook(args.workbook, contract)
    if result.errors:
        for error in result.errors:
            print(error)
        return 1
    print(f"Workbook {args.workbook} passed validation")
    return 0


def _handle_extract(args: argparse.Namespace) -> int:
    rows = extract_rows(args.workbook, args.worksheet)
    payload = json.dumps(rows, indent=2)
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(payload + "\n", encoding="utf-8")
        print(f"Wrote {len(rows)} rows to {args.output}")
    else:
        print(payload)
    return 0
