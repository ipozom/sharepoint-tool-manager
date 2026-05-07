from __future__ import annotations

import json
from dataclasses import dataclass
from pathlib import Path

from openpyxl import load_workbook

from .errors import WorkbookError


@dataclass(frozen=True)
class WorksheetContract:
    name: str
    headers: list[str]


@dataclass(frozen=True)
class WorkbookContract:
    worksheets: list[WorksheetContract]

    @classmethod
    def from_file(cls, contract_path: Path) -> "WorkbookContract":
        try:
            payload = json.loads(contract_path.read_text(encoding="utf-8"))
        except FileNotFoundError as exc:
            raise WorkbookError(f"Contract file not found: {contract_path}") from exc
        except json.JSONDecodeError as exc:
            raise WorkbookError(f"Contract file is not valid JSON: {contract_path}") from exc

        worksheet_payload = payload.get("worksheets")
        if not isinstance(worksheet_payload, list) or not worksheet_payload:
            raise WorkbookError("Contract must define a non-empty 'worksheets' list")

        worksheets: list[WorksheetContract] = []
        for item in worksheet_payload:
            name = str(item.get("name", "")).strip()
            headers = item.get("headers")
            if not name:
                raise WorkbookError("Each worksheet contract requires a name")
            if not isinstance(headers, list) or not headers:
                raise WorkbookError(f"Worksheet '{name}' must define a non-empty headers list")
            worksheets.append(WorksheetContract(name=name, headers=[str(header) for header in headers]))
        return cls(worksheets=worksheets)


@dataclass(frozen=True)
class ValidationResult:
    errors: list[str]


def validate_workbook(workbook_path: Path, contract: WorkbookContract) -> ValidationResult:
    workbook = _load_workbook(workbook_path)
    errors: list[str] = []
    for worksheet_contract in contract.worksheets:
        if worksheet_contract.name not in workbook.sheetnames:
            errors.append(f"Missing worksheet: {worksheet_contract.name}")
            continue
        worksheet = workbook[worksheet_contract.name]
        first_row = next(worksheet.iter_rows(min_row=1, max_row=1, values_only=True), ())
        actual_headers = ["" if cell is None else str(cell).strip() for cell in first_row]
        expected_headers = worksheet_contract.headers
        if actual_headers[: len(expected_headers)] != expected_headers:
            errors.append(
                f"Worksheet '{worksheet_contract.name}' headers do not match. Expected {expected_headers}, got {actual_headers}"
            )
    return ValidationResult(errors=errors)


def extract_rows(workbook_path: Path, worksheet_name: str) -> list[dict[str, object]]:
    workbook = _load_workbook(workbook_path)
    if worksheet_name not in workbook.sheetnames:
        raise WorkbookError(f"Worksheet not found: {worksheet_name}")
    worksheet = workbook[worksheet_name]
    iterator = worksheet.iter_rows(values_only=True)
    headers = next(iterator, None)
    if not headers:
        return []
    normalized_headers = ["" if header is None else str(header).strip() for header in headers]
    rows: list[dict[str, object]] = []
    for row in iterator:
        if row is None or all(cell in (None, "") for cell in row):
            continue
        record = {
            normalized_headers[index]: row[index] if index < len(row) else None
            for index in range(len(normalized_headers))
            if normalized_headers[index]
        }
        rows.append(record)
    return rows


def _load_workbook(workbook_path: Path):
    try:
        return load_workbook(workbook_path, read_only=True, data_only=True)
    except FileNotFoundError as exc:
        raise WorkbookError(f"Workbook file not found: {workbook_path}") from exc
    except OSError as exc:
        raise WorkbookError(f"Unable to read workbook: {workbook_path}") from exc
