from __future__ import annotations

import json
from pathlib import Path

from openpyxl import Workbook

from sharepoint_tool_manager.cli import main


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