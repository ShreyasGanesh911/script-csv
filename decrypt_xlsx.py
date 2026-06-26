from __future__ import annotations

import argparse
from pathlib import Path

import msoffcrypto
from msoffcrypto import exceptions as msoffcrypto_exceptions


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Decrypt an encrypted Excel workbook when you know the password."
    )
    parser.add_argument(
        "input_file",
        type=Path,
        help="Path to the encrypted .xlsx file.",
    )
    parser.add_argument(
        "-o",
        "--output",
        type=Path,
        help="Path for the decrypted .xlsx file. Defaults to <input_stem>_decrypted.xlsx.",
    )
    parser.add_argument(
        "--password",
        required=True,
        help="Password used to decrypt the workbook.",
    )
    return parser.parse_args()


def default_output_path(input_file: Path) -> Path:
    return input_file.with_name(f"{input_file.stem}_decrypted{input_file.suffix}")


def decrypt_workbook(input_file: Path, output_file: Path, password: str) -> None:
    with input_file.open("rb") as source:
        try:
            office_file = msoffcrypto.OfficeFile(source)
        except msoffcrypto_exceptions.FileFormatError as exc:
            raise ValueError(f"{input_file.name} is not a supported encrypted Office file.") from exc

        if not office_file.is_encrypted():
            raise ValueError(f"{input_file.name} is not encrypted.")

        office_file.load_key(password=password)

        output_file.parent.mkdir(parents=True, exist_ok=True)
        with output_file.open("wb") as destination:
            office_file.decrypt(destination)


def main() -> None:
    args = parse_args()
    output_file = args.output or default_output_path(args.input_file)
    decrypt_workbook(args.input_file, output_file, args.password)
    print(f"Decrypted workbook written to {output_file}")


if __name__ == "__main__":
    main()
