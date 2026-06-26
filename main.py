from __future__ import annotations

import argparse
from datetime import datetime
import json
import os
from io import BytesIO
from pathlib import Path
from typing import Iterable

import msoffcrypto
from msoffcrypto import exceptions as msoffcrypto_exceptions
from openpyxl import Workbook, load_workbook
from map import PASSWORD_KEY_MAP

DEFAULT_INPUT_DIR = Path("input")
DEFAULT_OUTPUT_DIR = Path("output")
DEFAULT_PASSWORDS_FILE = Path("passwords.json")


def default_output_path() -> Path:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    return DEFAULT_OUTPUT_DIR / f"disbursed_output_{timestamp}.xlsx"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Decrypt Excel files, collect rows where StageName is Disbursed, "
            "append the source file name as LSP, and write one merged workbook. "
            "By default, the script reads every .xlsx file from ./input."
        )
    )
    parser.add_argument(
        "input_path",
        nargs="?",
        type=Path,
        default=DEFAULT_INPUT_DIR,
        help="Optional path to a single .xlsx file or a directory. Defaults to ./input.",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        default=default_output_path(),
        help="Output workbook path. Defaults to ./output/disbursed_output_<timestamp>.xlsx.",
    )
    parser.add_argument(
        "--password",
        default=os.getenv("XLSX_PASSWORD"),
        help="Single password used for every encrypted workbook.",
    )
    parser.add_argument(
        "--passwords-json",
        type=Path,
        default=DEFAULT_PASSWORDS_FILE if DEFAULT_PASSWORDS_FILE.exists() else None,
        help=(
            "Optional JSON file mapping file name or file stem to password. "
            'Defaults to ./passwords.json when that file exists. Example: {"ABC.xlsx": "secret", "XYZ": "other-secret"}'
        ),
    )
    parser.add_argument(
        "--sheet-name",
        help="Optional sheet name. Defaults to the workbook's active sheet.",
    )
    return parser.parse_args()


def load_password_map(path: Path | None) -> dict[str, str]:
    if path is None:
        return {}

    with path.open("r", encoding="utf-8") as handle:
        data = json.load(handle)

    if not isinstance(data, dict):
        raise ValueError("Password JSON must be an object of filename/stem -> password.")

    invalid_keys = [
        key
        for key, value in data.items()
        if not isinstance(key, str) or not isinstance(value, str)
    ]
    if invalid_keys:
        raise ValueError("Password JSON keys and values must both be strings.")

    return data


def find_input_files(input_path: Path) -> list[Path]:
    if input_path.is_file():
        if input_path.suffix.lower() != ".xlsx":
            raise ValueError(f"Expected an .xlsx file, got: {input_path}")
        return [input_path]

    if not input_path.is_dir():
        raise ValueError(
            f"Input path does not exist: {input_path}. "
            f"Create the folder and place your .xlsx files inside it."
        )

    files = sorted(
        path
        for path in input_path.iterdir()
        if path.is_file() and path.suffix.lower() == ".xlsx"
    )
    if not files:
        raise ValueError(f"No .xlsx files found in directory: {input_path}")

    return files


def resolve_password(
    file_path: Path, default_password: str | None, password_map: dict[str, str]
) -> str | None:
    exact_match = password_map.get(file_path.name) or password_map.get(file_path.stem)
    if exact_match:
        return exact_match

    file_name = file_path.name.casefold()
    file_stem = file_path.stem.casefold()

    for key, password in password_map.items():
        normalized_key = key.casefold().strip()
        if normalized_key and (normalized_key in file_name or normalized_key in file_stem):
            return password

    return default_password


def open_workbook(file_path: Path, password: str | None):
    with file_path.open("rb") as handle:
        try:
            office_file = msoffcrypto.OfficeFile(handle)
        except msoffcrypto_exceptions.FileFormatError:
            return load_workbook(file_path, read_only=True, data_only=True)

        if office_file.is_encrypted():
            if not password:
                raise ValueError(
                    f"{file_path.name} is encrypted. Provide --password or --passwords-json."
                )

            decrypted = BytesIO()
            office_file.load_key(password=password)
            office_file.decrypt(decrypted)
            decrypted.seek(0)
            return load_workbook(decrypted, read_only=True, data_only=True)

    return load_workbook(file_path, read_only=True, data_only=True)


def select_sheet(workbook, sheet_name: str | None):
    if sheet_name is None:
        return workbook.active

    if sheet_name not in workbook.sheetnames:
        raise ValueError(
            f"Sheet '{sheet_name}' not found. Available sheets: {', '.join(workbook.sheetnames)}"
        )

    return workbook[sheet_name]


def normalized(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def trim_trailing_empty_headers(headers: list[str]) -> list[str]:
    trimmed = list(headers)
    while trimmed and trimmed[-1] == "":
        trimmed.pop()
    return trimmed


def extract_disbursed_rows(
    file_path: Path, password: str | None, sheet_name: str | None
) -> tuple[list[str], list[list[object]]]:
    workbook = open_workbook(file_path, password)
    try:
        sheet = select_sheet(workbook, sheet_name)
        rows = sheet.iter_rows(values_only=True)

        header_row = next(rows, None)
        if header_row is None:
            raise ValueError(f"{file_path.name} has an empty sheet.")

        headers = trim_trailing_empty_headers([normalized(cell) for cell in header_row])
        if "StageName" not in headers:
            raise ValueError(f"{file_path.name} does not contain a StageName column.")

        stage_index = headers.index("StageName")
        collected: list[list[object]] = []

        for row in rows:
            row_values = list(row[: len(headers)])
            if stage_index >= len(row_values):
                continue

            if normalized(row_values[stage_index]).casefold() == "disbursed":
                padded_row = row_values + [None] * (len(headers) - len(row_values))
                padded_row.append(file_path.stem)
                collected.append(padded_row)

        return headers, collected
    finally:
        workbook.close()


def ensure_matching_headers(
    reference_headers: list[str], candidate_headers: list[str], file_path: Path
) -> None:
    if candidate_headers != reference_headers:
        raise ValueError(
            f"{file_path.name} has different columns than the first processed file.\n"
            f"Expected: {reference_headers}\n"
            f"Found:    {candidate_headers}"
        )


def build_output(headers: list[str], rows: Iterable[list[object]], output_path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Disbursed"
    sheet.append(["LSP", *headers])

    for row in rows:
        lsp_value = row[-1]
        source_values = row[:-1]
        sheet.append([lsp_value, *source_values])

    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    workbook.close()


def main() -> None:
    try:
        args = parse_args()
        password_map = dict(PASSWORD_KEY_MAP)
        password_map.update(load_password_map(args.passwords_json))
        input_files = find_input_files(args.input_path)

        merged_rows: list[list[object]] = []
        headers: list[str] | None = None

        for file_path in input_files:
            password = resolve_password(file_path, args.password, password_map)
            file_headers, file_rows = extract_disbursed_rows(file_path, password, args.sheet_name)

            if headers is None:
                headers = file_headers
            else:
                ensure_matching_headers(headers, file_headers, file_path)

            merged_rows.extend(file_rows)

        if headers is None:
            raise ValueError("No workbook data was processed.")

        build_output(headers, merged_rows, args.output)
        print(f"Wrote {len(merged_rows)} matching rows to {args.output}")
    except ValueError as exc:
        raise SystemExit(str(exc)) from exc


if __name__ == "__main__":
    main()
