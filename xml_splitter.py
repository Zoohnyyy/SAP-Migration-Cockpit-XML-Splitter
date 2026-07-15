"""Core logic for splitting SAP Migration Cockpit SpreadsheetML (Excel 2003 XML) exports by max file size.

Unlike true .xlsx files, these exports are plain text XML (<Workbook><Worksheet>...<Table><Row>...).
Every worksheet (Introduction, Field List, and all data sheets) is preserved in every output file.

Data sheets are split by GROUPING ROWS BY THEIR LEADING KEY VALUE (e.g. the SAP product
number), not by row position. Every data sheet in a SAP migration template - main sheet or
sub-sheet - starts each row with the same key field (per SAP's template convention: the
technical field name in row 5 of every data sheet is the same leading column, e.g. "PRODUCT").
Splitting by row position alone would let one product's records land in different output
files across different sheets, since sub-sheets aren't ordered the same way as the main sheet
and can have a different number of rows per key (0, 1, or many). Grouping by key guarantees
every record belonging to the same key stays together in one output file, matching the
approach SAP's own official XML splitter tool uses (grouping sub-sheet rows against the
main sheet's key list) - generalized here to work across many differently-keyed sheets by
using each sheet's single leading column as the common grouping key.
"""
import os
import re
from dataclasses import dataclass, field
from typing import Callable, Optional

SAFETY_FACTOR = 0.92  # target 92% of the user-specified max size to leave headroom

WORKSHEET_RE = re.compile(r'<Worksheet ss:Name="([^"]*)">.*?</Worksheet>', re.S)
ROW_RE = re.compile(r'<Row\b.*?</Row>', re.S)
DATA_RE = re.compile(r'<Data\b[^>]*>(.*?)</Data>', re.S)
TABLE_OPEN_RE = re.compile(r'(<Table\b[^>]*?ss:ExpandedRowCount=")(\d+)(")')

# SAP's documented convention: row 4 (1-indexed) of a real data sheet holds the
# technical structure name (e.g. "S_MARA"), which SAP ERP table names are derived
# from. Reference/instruction sheets (Introduction, Field List) have no such row
# and must never have their rows split - only sliced-row-detected data sheets do.
STRUCTURE_NAME_ROW = 4
STRUCTURE_NAME_RE = re.compile(r'^S_[A-Z0-9_]+$')

# The last header row on every real data sheet is the long field-description row,
# which SAP always renders with "Tipo:"/"Lunghezza:" (Type:/Length:) markers -
# everything after it is actual record data. Detecting this per sheet (rather than
# assuming a fixed row count) means the split stays correct even if a different
# migration object's template uses a different header depth.
FIELD_DESCRIPTION_MARKERS = ("Tipo:", "Lunghezza:", "Type:", "Length:")

# Rows with no leading key value (blank first cell) can't be grouped - these are
# folded into whichever key-group happens to precede them, so they never end up
# stranded outside every group.
_UNKEYED = object()


def _is_data_sheet(worksheet_text: str) -> bool:
    row_matches = list(ROW_RE.finditer(worksheet_text))
    if len(row_matches) < STRUCTURE_NAME_ROW:
        return False
    structure_row = row_matches[STRUCTURE_NAME_ROW - 1].group(0)
    cells = DATA_RE.findall(structure_row)
    return bool(cells) and bool(STRUCTURE_NAME_RE.match(cells[0].strip()))


def _detect_header_row_count(row_matches: list) -> int:
    """Return how many leading rows are header/description rows for a data sheet.

    Scans for the last row containing a field-description marker (Tipo:/Lunghezza:)
    and treats everything up to and including it as header. Falls back to the
    structure-name row (row 4) plus one if no marker row is found.
    """
    last_marker_row = None
    for i, m in enumerate(row_matches):
        cells = DATA_RE.findall(m.group(0))
        if any(marker in cell for cell in cells for marker in FIELD_DESCRIPTION_MARKERS):
            last_marker_row = i
    if last_marker_row is not None:
        return last_marker_row + 1
    return min(STRUCTURE_NAME_ROW, len(row_matches))


def _row_key(row_text: str):
    """The grouping key for a data row: its first cell's value (e.g. the product number)."""
    cells = DATA_RE.findall(row_text)
    if not cells or cells[0].strip() == "":
        return _UNKEYED
    return cells[0].strip()


@dataclass
class SplitResult:
    output_files: list[str]
    total_data_rows: int


@dataclass
class _Sheet:
    name: str
    prefix: str
    suffix: str
    header_rows: int
    # Rows grouped in first-seen key order; _UNKEYED rows are merged into the
    # preceding key's group (or a leading synthetic group if none precede them).
    grouped_rows: list[tuple] = field(default_factory=list)  # list of (key, [row_text, ...])

    @property
    def is_static(self) -> bool:
        return not self.grouped_rows


def _group_rows_by_key(data_rows: list[str]) -> list[tuple]:
    """Group rows by key, merging ALL occurrences of a key even if they are not
    contiguous (some SAP sheets repeat the same key across non-adjacent row blocks,
    e.g. one block per valuation period) - a naive "merge only if same as previous
    row" approach would silently create two separate groups and one would then
    overwrite the other when indexed by key, dropping rows.
    """
    order: list = []
    rows_by_key: dict = {}
    last_real_key = None
    for row_text in data_rows:
        key = _row_key(row_text)
        if key is _UNKEYED:
            target = last_real_key if last_real_key is not None else _UNKEYED
        else:
            target = key
            last_real_key = key
        if target not in rows_by_key:
            rows_by_key[target] = []
            order.append(target)
        rows_by_key[target].append(row_text)
    return [(key, rows_by_key[key]) for key in order]


def _build_sheet(name: str, worksheet_text: str) -> _Sheet:
    row_matches = list(ROW_RE.finditer(worksheet_text))

    if not _is_data_sheet(worksheet_text):
        # Reference/instruction sheets (e.g. Introduction, Field List) have no
        # per-record rows to split - clone them byte-identical into every part.
        return _Sheet(name=name, prefix=worksheet_text, suffix="", header_rows=0)

    header_rows = _detect_header_row_count(row_matches)
    if len(row_matches) <= header_rows:
        return _Sheet(name=name, prefix=worksheet_text, suffix="", header_rows=header_rows)

    header_end = row_matches[header_rows - 1].end() if header_rows > 0 else row_matches[0].start()
    prefix = worksheet_text[:header_end]
    data_rows = [m.group(0) for m in row_matches[header_rows:]]
    suffix = worksheet_text[row_matches[-1].end():]

    return _Sheet(
        name=name, prefix=prefix, suffix=suffix, header_rows=header_rows,
        grouped_rows=_group_rows_by_key(data_rows),
    )


def detect_sheet_names(file_path: str) -> list[str]:
    with open(file_path, "r", encoding="utf-8", errors="replace") as f:
        content = f.read()
    return [m.group(1) for m in WORKSHEET_RE.finditer(content)]


def _byte_len(s: str) -> int:
    return len(s.encode("utf-8"))


def split_by_size(
    file_path: str,
    output_dir: str,
    max_size_mb: float,
    progress_cb: Optional[Callable[[str], None]] = None,
) -> SplitResult:
    def log(msg: str):
        if progress_cb:
            progress_cb(msg)

    os.makedirs(output_dir, exist_ok=True)
    # Decimal MB (1,000,000 bytes), matching SAP's documented limit and how Windows
    # Explorer/most upload validators report file size - NOT the 1024*1024 (MiB)
    # binary convention, which would silently let a file over SAP's real limit
    # slip through while still logging as "under 100 MB".
    max_bytes = max_size_mb * 1_000_000
    target_bytes = max_bytes * SAFETY_FACTOR

    log("Reading source XML file...")
    # newline="" preserves the source's original line endings (SAP exports use CRLF)
    # exactly as-is, so the byte-size measurements taken during splitting match what
    # actually gets written to disk - text-mode translation would silently inflate
    # or shrink the file relative to what was measured.
    with open(file_path, "r", encoding="utf-8", errors="replace", newline="") as f:
        content = f.read()

    preamble_end = content.find("<Worksheet ")
    if preamble_end == -1:
        raise ValueError("No <Worksheet> elements found - is this a SpreadsheetML (Excel XML) file?")
    preamble = content[:preamble_end]

    worksheet_matches = list(WORKSHEET_RE.finditer(content))
    if not worksheet_matches:
        raise ValueError("No <Worksheet> elements found - is this a SpreadsheetML (Excel XML) file?")
    tail = content[worksheet_matches[-1].end():]

    sheets = [_build_sheet(m.group(1), m.group(0)) for m in worksheet_matches]
    static_sheet_count = sum(1 for s in sheets if s.is_static)

    # Build the global, ordered list of unique keys by first appearance, scanning
    # every data sheet (not just the largest) so a key that only appears in a
    # sub-sheet is still accounted for.
    key_order: dict = {}  # key -> first-seen index
    for sheet in sheets:
        for key, _rows in sheet.grouped_rows:
            if key not in key_order:
                key_order[key] = len(key_order)
    all_keys = list(key_order.keys())

    if not all_keys:
        raise ValueError("No data rows found in any worksheet.")

    log(
        f"Found {len(sheets)} worksheet(s) ({static_sheet_count} static/reference, "
        f"{len(sheets) - static_sheet_count} data); {len(all_keys)} unique record key(s) "
        "(e.g. product numbers) found across all data sheets."
    )

    # Per sheet, index its groups by key for O(1) lookup while rendering a key range.
    sheet_group_maps = []
    for sheet in sheets:
        sheet_group_maps.append({key: rows for key, rows in sheet.grouped_rows})

    def render_sheet(sheet: _Sheet, group_map: dict, keys_slice: list) -> str:
        if sheet.is_static:
            return sheet.prefix
        rows_slice = []
        for key in keys_slice:
            rows_slice.extend(group_map.get(key, ()))
        prefix = TABLE_OPEN_RE.sub(
            lambda mo: mo.group(1) + str(sheet.header_rows + len(rows_slice)) + mo.group(3),
            sheet.prefix,
            count=1,
        )
        return prefix + "".join(rows_slice) + sheet.suffix

    def render_full(key_start: int, key_end: int) -> str:
        keys_slice = all_keys[key_start:key_end]
        parts = [preamble]
        for sheet, group_map in zip(sheets, sheet_group_maps):
            parts.append(render_sheet(sheet, group_map, keys_slice))
        parts.append(tail)
        return "".join(parts)

    base_name = os.path.splitext(os.path.basename(file_path))[0]
    output_files: list[str] = []
    total_keys = len(all_keys)

    key_idx = 0
    part_num = 1

    while key_idx < total_keys:
        remaining = total_keys - key_idx

        # Re-probe bytes/key for *this* part, since group size varies a lot
        # (some products have many sub-sheet rows, others have none).
        baseline_bytes = _byte_len(render_full(key_idx, key_idx))
        probe_n = min(200, remaining)
        probe_bytes = _byte_len(render_full(key_idx, key_idx + probe_n))
        bytes_per_key = max((probe_bytes - baseline_bytes) / probe_n, 1.0)
        adjust_keys = max(10, probe_n // 4)

        est_keys = max(1, min(remaining, int((target_bytes - baseline_bytes) / bytes_per_key)))

        chunk_start = key_idx
        chunk_end = min(key_idx + est_keys, total_keys)

        text = render_full(chunk_start, chunk_end)
        size = _byte_len(text)

        # Shrink if over the hard limit.
        while size > max_bytes and (chunk_end - chunk_start) > adjust_keys:
            chunk_end -= adjust_keys
            text = render_full(chunk_start, chunk_end)
            size = _byte_len(text)

        # Grow greedily until just under the limit or out of keys, shrinking the
        # step size instead of giving up once a step would overshoot.
        while chunk_end < total_keys and size < target_bytes:
            extra = min(adjust_keys, total_keys - chunk_end)
            new_end = chunk_end + extra
            new_text = render_full(chunk_start, new_end)
            new_size = _byte_len(new_text)
            if new_size > max_bytes:
                if extra <= 1:
                    break
                adjust_keys = max(1, extra // 2)
                continue
            chunk_end, text, size = new_end, new_text, new_size

        # Guarantee forward progress even if a single key's rows alone exceed the limit.
        if chunk_end <= chunk_start:
            chunk_end = chunk_start + 1
            text = render_full(chunk_start, chunk_end)
            size = _byte_len(text)

        output_path = os.path.join(output_dir, f"{base_name}_part_{part_num}.xml")
        # newline="" prevents Python's text-mode \n -> \r\n translation on Windows,
        # which would otherwise inflate the file beyond the size we just measured
        # and calibrated against (silently pushing parts over the byte limit).
        with open(output_path, "w", encoding="utf-8", newline="") as f:
            f.write(text)

        keys_in_chunk = chunk_end - chunk_start
        log(f"Saved {output_path} ({keys_in_chunk} record(s), {size / 1_000_000:.1f} MB)")
        if size > max_bytes:
            log(
                f"  Warning: part {part_num} is {size / 1_000_000:.1f} MB, "
                f"over the {max_size_mb:.0f} MB limit. A single record's data may be too "
                "large to fit under this limit alone; consider raising the max size."
            )

        output_files.append(output_path)
        key_idx = chunk_end
        part_num += 1

    total_data_rows = sum(len(rows) for sheet in sheets for _key, rows in sheet.grouped_rows)
    return SplitResult(output_files=output_files, total_data_rows=total_data_rows)
