#!/usr/bin/env python3
"""Extract storage modulus values at 1 Hz from Anton Paar frequency sweep Excel files.

The script searches every worksheet for tables that contain a frequency column and a
storage-modulus column. Each detected pair is treated as one replicate. If the exact
frequency is not present, the closest point within the configured tolerance is used.
"""
from __future__ import annotations

import argparse
import csv
import math
import re
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable

from openpyxl import load_workbook

FREQUENCY_PATTERNS = (
    re.compile(r"\bf\b", re.IGNORECASE),
    re.compile(r"freq", re.IGNORECASE),
    re.compile(r"frequency", re.IGNORECASE),
    re.compile(r"angular\s+frequency", re.IGNORECASE),
)

STORAGE_MODULUS_PATTERNS = (
    re.compile(r"G\s*['′’]"),
    re.compile(r"storage\s+modulus", re.IGNORECASE),
    re.compile(r"elastic\s+modulus", re.IGNORECASE),
)


@dataclass(frozen=True)
class ReplicateValue:
    file: Path
    sheet: str
    replicate: int
    frequency_hz: float
    storage_modulus: float
    source_row: int
    frequency_header: str
    storage_modulus_header: str


def normalized_text(value: object) -> str:
    """Return a compact text representation for header matching."""
    if value is None:
        return ""
    return " ".join(str(value).replace("\n", " ").split())


def is_frequency_header(text: str) -> bool:
    text = normalized_text(text)
    if not text:
        return False
    if "rad" in text.lower():
        return False
    return any(pattern.search(text) for pattern in FREQUENCY_PATTERNS)


def is_storage_modulus_header(text: str) -> bool:
    text = normalized_text(text)
    if not text:
        return False
    return any(pattern.search(text) for pattern in STORAGE_MODULUS_PATTERNS)


def as_float(value: object) -> float | None:
    """Convert Anton Paar/OpenPyXL cell values to float when possible."""
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return float(value) if math.isfinite(float(value)) else None
    text = str(value).strip().replace("\u00a0", " ")
    if not text:
        return None
    text = text.split()[0].replace(",", ".")
    try:
        number = float(text)
    except ValueError:
        return None
    return number if math.isfinite(number) else None


def closest_row(
    rows: list[tuple[int, tuple[object, ...]]],
    frequency_column: int,
    modulus_column: int,
    target_hz: float,
    tolerance_hz: float,
) -> tuple[int, float, float] | None:
    best: tuple[float, int, float, float] | None = None
    for row_number, row in rows:
        frequency = as_float(row[frequency_column]) if frequency_column < len(row) else None
        modulus = as_float(row[modulus_column]) if modulus_column < len(row) else None
        if frequency is None or modulus is None:
            continue
        distance = abs(frequency - target_hz)
        if distance <= tolerance_hz and (best is None or distance < best[0]):
            best = (distance, row_number, frequency, modulus)
    if best is None:
        return None
    _, row_number, frequency, modulus = best
    return row_number, frequency, modulus


def extract_from_workbook(path: Path, target_hz: float, tolerance_hz: float) -> list[ReplicateValue]:
    workbook = load_workbook(path, data_only=True, read_only=True)
    results: list[ReplicateValue] = []

    try:
        for worksheet in workbook.worksheets:
            rows = [(idx, tuple(row)) for idx, row in enumerate(worksheet.iter_rows(values_only=True), start=1)]
            for header_index, (header_row_number, header_row) in enumerate(rows):
                headers = [normalized_text(cell) for cell in header_row]
                frequency_columns = [idx for idx, header in enumerate(headers) if is_frequency_header(header)]
                modulus_columns = [idx for idx, header in enumerate(headers) if is_storage_modulus_header(header)]
                if not frequency_columns or not modulus_columns:
                    continue

                data_rows = rows[header_index + 1 :]
                for frequency_column, modulus_column in zip(frequency_columns, modulus_columns):
                    match = closest_row(data_rows, frequency_column, modulus_column, target_hz, tolerance_hz)
                    if match is None:
                        continue
                    source_row, frequency, modulus = match
                    results.append(
                        ReplicateValue(
                            file=path,
                            sheet=worksheet.title,
                            replicate=len(results) + 1,
                            frequency_hz=frequency,
                            storage_modulus=modulus,
                            source_row=source_row,
                            frequency_header=headers[frequency_column],
                            storage_modulus_header=headers[modulus_column],
                        )
                    )
    finally:
        workbook.close()

    return results


def iter_excel_files(paths: Iterable[Path]) -> Iterable[Path]:
    for path in paths:
        if path.is_dir():
            yield from sorted(path.glob("*.xls*"))
        else:
            yield path


def write_csv(results: list[ReplicateValue], output: Path | None) -> None:
    fieldnames = [
        "file",
        "sheet",
        "replicate",
        "frequency_hz",
        "storage_modulus",
        "source_row",
        "frequency_header",
        "storage_modulus_header",
    ]
    handle = output.open("w", newline="", encoding="utf-8") if output else sys.stdout
    try:
        writer = csv.DictWriter(handle, fieldnames=fieldnames)
        writer.writeheader()
        for result in results:
            writer.writerow(
                {
                    "file": str(result.file),
                    "sheet": result.sheet,
                    "replicate": result.replicate,
                    "frequency_hz": result.frequency_hz,
                    "storage_modulus": result.storage_modulus,
                    "source_row": result.source_row,
                    "frequency_header": result.frequency_header,
                    "storage_modulus_header": result.storage_modulus_header,
                }
            )
    finally:
        if output:
            handle.close()


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Extract storage modulus (G') values at 1 Hz from Anton Paar frequency sweep Excel files."
    )
    parser.add_argument("paths", nargs="+", type=Path, help="Excel file(s) or folder(s) containing .xls/.xlsx files.")
    parser.add_argument("-o", "--output", type=Path, help="Optional CSV output path. Defaults to stdout.")
    parser.add_argument("--target-hz", type=float, default=1.0, help="Target frequency in Hz. Default: 1.0.")
    parser.add_argument(
        "--tolerance-hz",
        type=float,
        default=0.02,
        help="Maximum allowed distance from the target frequency. Default: 0.02 Hz.",
    )
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    all_results: list[ReplicateValue] = []
    for excel_file in iter_excel_files(args.paths):
        try:
            all_results.extend(extract_from_workbook(excel_file, args.target_hz, args.tolerance_hz))
        except Exception as exc:  # noqa: BLE001 - keep processing other files and report the failing workbook.
            print(f"WARNING: could not process {excel_file}: {exc}", file=sys.stderr)

    write_csv(all_results, args.output)
    if not all_results:
        print("WARNING: no storage-modulus values were found at the requested frequency.", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
