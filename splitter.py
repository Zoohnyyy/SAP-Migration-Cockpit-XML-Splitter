"""Core logic for splitting SAP Migration Cockpit Excel templates by max file size."""
import math
import os
from dataclasses import dataclass
from typing import Callable, Optional

from openpyxl import load_workbook

SAFETY_FACTOR = 0.92  # target 92% of the user-specified max size to leave headroom
PROBE_ROWS = 500  # rows used to estimate bytes-per-row for a chunk
ADJUST_ROWS = 200  # rows to add/remove per correction step if the estimate is off


@dataclass
class SplitResult:
    output_files: list[str]
    total_data_rows: int


def detect_sheet_names(file_path: str) -> list[str]:
    wb = load_workbook(file_path, read_only=True)
    names = wb.sheetnames
    wb.close()
    return names


def split_by_size(
    file_path: str,
    output_dir: str,
    sheet_name: str,
    header_rows: int,
    max_size_mb: float,
    progress_cb: Optional[Callable[[str], None]] = None,
) -> SplitResult:
    """Split `sheet_name`'s data rows (after `header_rows`) across multiple copies
    of the source workbook, each kept under `max_size_mb` (with a safety margin).

    Every output file is a full clone of the source workbook, so all other sheets
    (Introduction, Field List, hidden metadata, etc.) are preserved untouched.
    """
    def log(msg: str):
        if progress_cb:
            progress_cb(msg)

    os.makedirs(output_dir, exist_ok=True)
    # Decimal MB (1,000,000 bytes), matching SAP's documented limit and how Windows
    # Explorer/most upload validators report file size.
    max_bytes = max_size_mb * 1_000_000
    target_bytes = max_bytes * SAFETY_FACTOR

    wb_source = load_workbook(file_path, data_only=False)
    if sheet_name not in wb_source.sheetnames:
        raise ValueError(f"Sheet '{sheet_name}' not found in the workbook.")
    source_sheet = wb_source[sheet_name]
    max_row = source_sheet.max_row

    if max_row <= header_rows:
        wb_source.close()
        raise ValueError("No data rows found below the header rows.")

    log("Reading source data rows into memory...")
    data_rows = [
        [cell.value for cell in row]
        for row in source_sheet.iter_rows(min_row=header_rows + 1, max_row=max_row)
    ]
    wb_source.close()

    total_rows = len(data_rows)
    base_name = os.path.splitext(os.path.basename(file_path))[0]
    output_files: list[str] = []
    tmp_path = os.path.join(output_dir, f"~{base_name}_probe.xlsx")

    def new_chunk_workbook():
        wb = load_workbook(file_path, data_only=False)
        sheet = wb[sheet_name]
        if sheet.max_row > header_rows:
            sheet.delete_rows(header_rows + 1, sheet.max_row - header_rows)
        return wb, sheet

    # Estimate baseline (header-only) size and marginal bytes/row from one probe batch.
    wb_probe, sheet_probe = new_chunk_workbook()
    wb_probe.save(tmp_path)
    baseline_bytes = os.path.getsize(tmp_path)

    probe_n = min(PROBE_ROWS, total_rows)
    for r in range(probe_n):
        sheet_probe.append(data_rows[r])
    wb_probe.save(tmp_path)
    probe_bytes = os.path.getsize(tmp_path)
    wb_probe.close()
    os.remove(tmp_path)

    bytes_per_row = max((probe_bytes - baseline_bytes) / probe_n, 1.0)
    log(f"Estimated ~{bytes_per_row:.1f} bytes/row (baseline {baseline_bytes / 1024:.1f} KB).")

    row_idx = 0
    part_num = 1

    while row_idx < total_rows:
        remaining = total_rows - row_idx
        est_rows = max(1, min(remaining, int((target_bytes - baseline_bytes) / bytes_per_row)))

        wb_chunk, chunk_sheet = new_chunk_workbook()
        output_path = os.path.join(output_dir, f"{base_name}_part_{part_num}.xlsx")

        chunk_start = row_idx
        chunk_end = min(row_idx + est_rows, total_rows)
        for r in range(chunk_start, chunk_end):
            chunk_sheet.append(data_rows[r])
        wb_chunk.save(output_path)
        size = os.path.getsize(output_path)

        # A few cheap correction passes if the linear estimate was off.
        corrections = 0
        while size > max_bytes and (chunk_end - chunk_start) > ADJUST_ROWS and corrections < 8:
            chunk_end -= ADJUST_ROWS
            wb_chunk.close()
            wb_chunk, chunk_sheet = new_chunk_workbook()
            for r in range(chunk_start, chunk_end):
                chunk_sheet.append(data_rows[r])
            wb_chunk.save(output_path)
            size = os.path.getsize(output_path)
            corrections += 1

        while (
            size < target_bytes
            and chunk_end < total_rows
            and corrections < 8
        ):
            extra = min(ADJUST_ROWS, total_rows - chunk_end)
            for r in range(chunk_end, chunk_end + extra):
                chunk_sheet.append(data_rows[r])
            chunk_end += extra
            wb_chunk.save(output_path)
            new_size = os.path.getsize(output_path)
            if new_size > max_bytes:
                # overshoot: revert this addition and stop growing
                chunk_end -= extra
                wb_chunk.close()
                wb_chunk, chunk_sheet = new_chunk_workbook()
                for r in range(chunk_start, chunk_end):
                    chunk_sheet.append(data_rows[r])
                wb_chunk.save(output_path)
                size = os.path.getsize(output_path)
                break
            size = new_size
            corrections += 1

        rows_in_chunk = chunk_end - chunk_start
        row_idx = chunk_end
        log(f"Saved {output_path} ({rows_in_chunk} rows, {size / 1_000_000:.1f} MB)")

        if size > max_bytes:
            log(
                f"  Warning: part {part_num} is {size / 1_000_000:.1f} MB, "
                f"over the {max_size_mb:.0f} MB limit. Consider lowering the target size."
            )

        output_files.append(output_path)
        wb_chunk.close()
        part_num += 1

    return SplitResult(output_files=output_files, total_data_rows=total_rows)
