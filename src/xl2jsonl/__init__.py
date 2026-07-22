"""xl2jsonl - Convert Excel files to JSONL with robust merged-cell handling."""

from __future__ import annotations

import logging
from pathlib import Path
from typing import Iterator

from xl2jsonl.chunker import sheet_to_records
from xl2jsonl.loader import load_workbook
from xl2jsonl.models import RowRecord
from xl2jsonl.writer import record_to_dict, write_jsonl

logger = logging.getLogger(__name__)


def convert(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    sheets: list[str | int] | None = None,
    engine: str = "auto",
    header_row: int | None = None,
    skip_empty_rows: bool = True,
    ignore_sheet_errors: bool = False,
    include_hidden: bool = False,
) -> list[dict] | int:
    """Convert an Excel file to JSONL.

    If output_path is given, writes JSONL file and returns row count.
    If output_path is None, returns list of dicts.

    If ``ignore_sheet_errors`` is True, sheets that fail to load or parse are
    logged and skipped instead of aborting the whole conversion.

    Hidden and veryHidden sheets are skipped by default; set
    ``include_hidden`` to True to convert them too. Explicitly selecting a
    hidden sheet via ``sheets`` always includes it.
    """
    input_path = Path(input_path)
    records = iter_records(
        input_path,
        sheets=sheets,
        engine=engine,
        header_row=header_row,
        skip_empty_rows=skip_empty_rows,
        ignore_sheet_errors=ignore_sheet_errors,
        include_hidden=include_hidden,
    )

    if output_path is not None:
        return write_jsonl(records, Path(output_path))

    return [record_to_dict(r) for r in records]


def iter_records(
    input_path: str | Path,
    *,
    sheets: list[str | int] | None = None,
    engine: str = "auto",
    header_row: int | None = None,
    skip_empty_rows: bool = True,
    ignore_sheet_errors: bool = False,
    include_hidden: bool = False,
) -> Iterator[RowRecord]:
    """Lazy iterator over all records from an Excel file.

    If ``ignore_sheet_errors`` is True, a sheet that fails to load or parse is
    logged and skipped without emitting partial records for that sheet.

    Hidden and veryHidden sheets are skipped by default unless
    ``include_hidden`` is True (or the sheet is explicitly selected).
    """
    input_path = Path(input_path)
    filename = input_path.name
    sheet_data_list = load_workbook(
        input_path,
        sheets=sheets,
        engine=engine,
        ignore_sheet_errors=ignore_sheet_errors,
        include_hidden=include_hidden,
    )

    for sheet in sheet_data_list:
        try:
            # Materialize per sheet so a mid-sheet failure doesn't emit a
            # partial record set for that sheet.
            records = list(
                sheet_to_records(
                    sheet,
                    filename=filename,
                    header_row=header_row,
                    skip_empty_rows=skip_empty_rows,
                )
            )
        except Exception as exc:
            if not ignore_sheet_errors:
                raise
            logger.warning(
                "Sheet '%s' failed to parse, skipping: %s", sheet.name, exc
            )
            continue
        yield from records
