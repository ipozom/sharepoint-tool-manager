from __future__ import annotations

import json
from pathlib import Path
from types import SimpleNamespace

from openpyxl import Workbook
import pytest

from sharepoint_tool_manager.cli import main
from sharepoint_tool_manager.config import RunnerCatalog
from sharepoint_tool_manager.errors import ConfigurationError
from sharepoint_tool_manager.sharepoint import _encode_share_url


def test_extract_command_writes_json(tmp_path: Path) -> None:
    workbook_path = tmp_path / "sample.xlsx"
    output_path = tmp_path / "rows.json"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Data"
    worksheet.append(["Id", "Name"])
    worksheet.append([1, "Alpha"])
    workbook.save(workbook_path)

    exit_code = main(
        [
            "extract",
            "--workbook",
            str(workbook_path),
            "--worksheet",
            "Data",
            "--output",
            str(output_path),
        ]
    )

    assert exit_code == 0
    assert json.loads(output_path.read_text(encoding="utf-8")) == [{"Id": 1, "Name": "Alpha"}]


def test_validate_command_reports_success(tmp_path: Path, capsys) -> None:
    workbook_path = tmp_path / "sample.xlsx"
    contract_path = tmp_path / "contract.json"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Data"
    worksheet.append(["Id", "Name"])
    workbook.save(workbook_path)
    contract_path.write_text(
        json.dumps({"worksheets": [{"name": "Data", "headers": ["Id", "Name"]}]}, indent=2),
        encoding="utf-8",
    )

    exit_code = main(["validate", "--workbook", str(workbook_path), "--contract", str(contract_path)])

    assert exit_code == 0
    assert "passed validation" in capsys.readouterr().out


def test_run_command_executes_validate_runner_from_config(tmp_path: Path, capsys) -> None:
    workbook_path = tmp_path / "sample.xlsx"
    contract_path = tmp_path / "contract.json"
    config_path = tmp_path / "runners.json"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Data"
    worksheet.append(["Id", "Name"])
    workbook.save(workbook_path)
    contract_path.write_text(
        json.dumps({"worksheets": [{"name": "Data", "headers": ["Id", "Name"]}]}, indent=2),
        encoding="utf-8",
    )
    config_path.write_text(
        json.dumps(
            {
                "runners": {
                    "validate-data": {
                        "command": "validate",
                        "workbook": "sample.xlsx",
                        "contract": "contract.json",
                    }
                }
            },
            indent=2,
        ),
        encoding="utf-8",
    )

    exit_code = main(["run", "--config", str(config_path), "--runner", "validate-data"])

    assert exit_code == 0
    assert "passed validation" in capsys.readouterr().out


def test_run_command_executes_extract_runner_from_config(tmp_path: Path) -> None:
    workbook_path = tmp_path / "sample.xlsx"
    config_path = tmp_path / "runners.json"
    output_path = tmp_path / "artifacts" / "rows.json"
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = "Data"
    worksheet.append(["Id", "Name"])
    worksheet.append([1, "Alpha"])
    workbook.save(workbook_path)
    config_path.write_text(
        json.dumps(
            {
                "runners": {
                    "extract-data": {
                        "command": "extract",
                        "workbook": "sample.xlsx",
                        "worksheet": "Data",
                        "output": "artifacts/rows.json",
                    }
                }
            },
            indent=2,
        ),
        encoding="utf-8",
    )

    exit_code = main(["run", "--config", str(config_path), "--runner", "extract-data"])

    assert exit_code == 0
    assert json.loads(output_path.read_text(encoding="utf-8")) == [{"Id": 1, "Name": "Alpha"}]


def test_compare_command_reports_added_removed_and_changed(tmp_path: Path) -> None:
    before_workbook_path = tmp_path / "before.xlsx"
    after_workbook_path = tmp_path / "after.xlsx"
    output_path = tmp_path / "comparison.json"

    before_workbook = Workbook()
    before_worksheet = before_workbook.active
    before_worksheet.title = "Data"
    before_worksheet.append(["Id", "Name", "Status"])
    before_worksheet.append([1, "Alpha", "active"])
    before_worksheet.append([2, "Beta", "active"])
    before_workbook.save(before_workbook_path)

    after_workbook = Workbook()
    after_worksheet = after_workbook.active
    after_worksheet.title = "Data"
    after_worksheet.append(["Id", "Name", "Status"])
    after_worksheet.append([2, "Beta", "paused"])
    after_worksheet.append([3, "Gamma", "active"])
    after_workbook.save(after_workbook_path)

    exit_code = main(
        [
            "compare",
            "--before-workbook",
            str(before_workbook_path),
            "--after-workbook",
            str(after_workbook_path),
            "--worksheet",
            "Data",
            "--key-column",
            "Id",
            "--output",
            str(output_path),
        ]
    )

    assert exit_code == 0
    assert json.loads(output_path.read_text(encoding="utf-8")) == {
        "added": [{"Id": 3, "Name": "Gamma", "Status": "active"}],
        "removed": [{"Id": 1, "Name": "Alpha", "Status": "active"}],
        "changed": [
            {
                "key": 2,
                "before": {"Id": 2, "Name": "Beta", "Status": "active"},
                "after": {"Id": 2, "Name": "Beta", "Status": "paused"},
            }
        ],
    }


def test_run_command_executes_compare_runner_with_hyphenated_option_names(tmp_path: Path) -> None:
    before_workbook_path = tmp_path / "before.xlsx"
    after_workbook_path = tmp_path / "after.xlsx"
    config_path = tmp_path / "runners.json"
    output_path = tmp_path / "diffs" / "comparison.json"

    before_workbook = Workbook()
    before_worksheet = before_workbook.active
    before_worksheet.title = "Data"
    before_worksheet.append(["Id", "Name"])
    before_worksheet.append([1, "Alpha"])
    before_workbook.save(before_workbook_path)

    after_workbook = Workbook()
    after_worksheet = after_workbook.active
    after_worksheet.title = "Data"
    after_worksheet.append(["Id", "Name"])
    after_worksheet.append([1, "Alpha Updated"])
    after_workbook.save(after_workbook_path)

    config_path.write_text(
        json.dumps(
            {
                "runners": {
                    "compare-data": {
                        "command": "compare",
                        "before-workbook": "before.xlsx",
                        "after-workbook": "after.xlsx",
                        "worksheet": "Data",
                        "key-column": "Id",
                        "output": "diffs/comparison.json",
                    }
                }
            },
            indent=2,
        ),
        encoding="utf-8",
    )

    exit_code = main(["run", "--config", str(config_path), "--runner", "compare-data"])

    assert exit_code == 0
    assert json.loads(output_path.read_text(encoding="utf-8")) == {
        "added": [],
        "removed": [],
        "changed": [
            {
                "key": 1,
                "before": {"Id": 1, "Name": "Alpha"},
                "after": {"Id": 1, "Name": "Alpha Updated"},
            }
        ],
    }


def test_runner_catalog_supports_fetch_share_url(tmp_path: Path) -> None:
    config_path = tmp_path / "runners.json"
    config_path.write_text(
        json.dumps(
            {
                "runners": {
                    "fetch-source": {
                        "command": "fetch",
                        "share_url": "https://solucionesnetready-my.sharepoint.com/:x:/r/personal/ipozo_netreadysolutions_com/_layouts/15/Doc2.aspx?action=editNew&sourcedoc=%7Bffb6b311-f001-401d-803c-bac06531ee77%7D&wdExp=TEAMS-TREATMENT&web=1",
                        "output": "downloads/source.xlsx",
                    }
                }
            },
            indent=2,
        ),
        encoding="utf-8",
    )

    namespace = RunnerCatalog.from_file(config_path).get_namespace("fetch-source")

    assert namespace.command == "fetch"
    assert namespace.share_url.startswith("https://solucionesnetready-my.sharepoint.com/")
    assert namespace.output == tmp_path / "downloads" / "source.xlsx"


def test_runner_catalog_requires_share_url_or_drive_path_for_fetch(tmp_path: Path) -> None:
    config_path = tmp_path / "runners.json"
    config_path.write_text(
        json.dumps(
            {
                "runners": {
                    "fetch-source": {
                        "command": "fetch",
                        "output": "downloads/source.xlsx",
                    }
                }
            },
            indent=2,
        ),
        encoding="utf-8",
    )

    with pytest.raises(ConfigurationError, match="must define either 'share_url'"):
        RunnerCatalog.from_file(config_path)


def test_encode_share_url_produces_graph_share_identifier() -> None:
    share_url = "https://contoso.sharepoint.com/:x:/r/personal/user_contoso_com/Documents/example.xlsx?web=1"

    encoded = _encode_share_url(share_url)

    assert encoded.startswith("u!")
    assert "/" not in encoded
    assert "+" not in encoded