from __future__ import annotations

import argparse
import json
from pathlib import Path

from .auth import AuthConfig, TokenProvider
from .config import RunnerCatalog
from .errors import ConfigurationError
from .errors import SharePointToolManagerError
from .sharepoint import GraphSharePointClient
from .workbook import WorkbookContract, compare_worksheets, extract_rows, validate_workbook


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="sharepoint-tool-manager",
        description="Download and process SharePoint-hosted Excel workbooks.",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    fetch_parser = subparsers.add_parser("fetch", help="Download a workbook from SharePoint")
    fetch_parser.add_argument("--share-url", help="SharePoint or OneDrive sharing URL for the workbook")
    fetch_parser.add_argument("--site-host", help="SharePoint host, for example contoso.sharepoint.com")
    fetch_parser.add_argument("--site-path", help="Site path, for example /sites/Finance")
    fetch_parser.add_argument("--drive-id", help="Drive identifier containing the workbook")
    fetch_parser.add_argument("--item-path", help="Drive-relative path to the workbook")
    fetch_parser.add_argument("--output", required=True, type=Path, help="Path to write the downloaded workbook")

    validate_parser = subparsers.add_parser("validate", help="Validate workbook structure")
    validate_parser.add_argument("--workbook", required=True, type=Path, help="Path to the local workbook")
    validate_parser.add_argument("--contract", required=True, type=Path, help="JSON contract file")

    extract_parser = subparsers.add_parser("extract", help="Extract worksheet rows to JSON")
    extract_parser.add_argument("--workbook", required=True, type=Path, help="Path to the local workbook")
    extract_parser.add_argument("--worksheet", required=True, help="Worksheet to read")
    extract_parser.add_argument("--output", type=Path, help="Optional path to write JSON output")

    compare_parser = subparsers.add_parser("compare", help="Compare worksheet rows between two workbooks")
    compare_parser.add_argument("--before-workbook", required=True, type=Path, help="Path to the earlier workbook")
    compare_parser.add_argument("--after-workbook", required=True, type=Path, help="Path to the later workbook")
    compare_parser.add_argument("--worksheet", required=True, help="Worksheet to compare")
    compare_parser.add_argument("--key-column", required=True, help="Column used to identify rows across snapshots")
    compare_parser.add_argument("--output", type=Path, help="Optional path to write JSON diff output")

    run_parser = subparsers.add_parser("run", help="Run a named runner from a JSON config file")
    run_parser.add_argument("--config", required=True, type=Path, help="Path to the runner config JSON file")
    run_parser.add_argument("--runner", required=True, help="Runner name to execute")

    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return _execute_command(args)
    except SharePointToolManagerError as exc:
        parser.exit(status=1, message=f"error: {exc}\n")
    return 0


def _execute_command(args: argparse.Namespace) -> int:
    if args.command == "fetch":
        return _handle_fetch(args)
    if args.command == "validate":
        return _handle_validate(args)
    if args.command == "extract":
        return _handle_extract(args)
    if args.command == "compare":
        return _handle_compare(args)
    if args.command == "run":
        return _handle_run(args)
    raise ConfigurationError(f"Unsupported command: {args.command}")


def _handle_fetch(args: argparse.Namespace) -> int:
    auth_config = AuthConfig.from_env()
    token_provider = TokenProvider(auth_config)
    client = GraphSharePointClient(token_provider)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    if args.share_url:
        client.download_shared_item(share_url=args.share_url, output_path=args.output)
    else:
        missing_arguments = [
            argument_name
            for argument_name in ("site_host", "site_path", "drive_id", "item_path")
            if not getattr(args, argument_name)
        ]
        if missing_arguments:
            raise ConfigurationError(
                "Fetch requires either --share-url or all of: --site-host, --site-path, --drive-id, --item-path"
            )
        site_id = client.resolve_site_id(site_host=args.site_host, site_path=args.site_path)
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


def _handle_compare(args: argparse.Namespace) -> int:
    comparison = compare_worksheets(
        before_workbook_path=args.before_workbook,
        after_workbook_path=args.after_workbook,
        worksheet_name=args.worksheet,
        key_column=args.key_column,
    )
    payload = json.dumps(comparison.to_dict(), indent=2, default=str)
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(payload + "\n", encoding="utf-8")
        print(
            "Compared workbooks: "
            f"{len(comparison.added)} added, "
            f"{len(comparison.removed)} removed, "
            f"{len(comparison.changed)} changed"
        )
    else:
        print(payload)
    return 0


def _handle_run(args: argparse.Namespace) -> int:
    runner_catalog = RunnerCatalog.from_file(args.config)
    runner_args = runner_catalog.get_namespace(args.runner)
    return _execute_command(runner_args)
