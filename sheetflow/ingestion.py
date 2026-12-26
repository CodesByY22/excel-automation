"""Safe, local-only Excel and CSV file ingestion engine for SheetFlow.

Features:
- Multi-file XLSX/XLSM/CSV support with configurable size limits
- SHA-256 content hashing to prevent accidental duplicate file uploads
- Auto-detection of Excel table header rows on formatted/banner sheets
- Safe removal of completely empty unnamed margin columns and blank rows
- CSV encoding and delimiter detection with explicit override options
- Leading-zero identifier preservation (Order ID, SKU, Phone, ZIP, Code, etc.)
- Original source file and worksheet tracking on every imported row
"""

from __future__ import annotations

import csv
import io
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Iterable, Sequence

import pandas as pd

from config import (
    CSV_DELIMITERS,
    CSV_ENCODINGS,
    MAX_FILE_SIZE_MB,
    MAX_SHEETS_SCANNED_PER_FILE,
    META_ROW_UID,
    META_SOURCE_FILE,
    META_SOURCE_SHEET,
    SUPPORTED_EXTENSIONS,
)
from sheetflow.utils import canonical_header, format_file_size, logger, sha256_bytes


# Columns matching these tokens should retain string type so leading zeros are never stripped.
IDENTIFIER_TOKENS = (
    "id",
    "sku",
    "code",
    "zip",
    "postal",
    "pincode",
    "pin code",
    "phone",
    "mobile",
    "account",
    "invoice",
    "receipt",
    "barcode",
    "order no",
    "order number",
    "gst",
    "pan",
    "ifsc",
)


@dataclass
class CSVLoadOptions:
    encoding: str | None = None   # None = auto-detect
    delimiter: str | None = None  # None = auto-detect


@dataclass
class LoadedTable:
    """Single loaded worksheet or CSV table with full ingestion metadata."""

    source_name: str
    sheet_name: str | None
    df: pd.DataFrame
    row_count: int
    col_count: int
    file_size_bytes: int = 0
    file_hash: str = ""
    available_sheets: list[str] = field(default_factory=list)
    encoding_used: str | None = None
    delimiter_used: str | None = None
    header_row_1based: int = 1
    warnings: list[str] = field(default_factory=list)
    info_notes: list[str] = field(default_factory=list)
    error: str | None = None
    dataset_role: str = "general"  # "sales", "expenses", "inventory", or "general"

    @property
    def is_valid(self) -> bool:
        return self.error is None

    @property
    def display_size(self) -> str:
        return format_file_size(self.file_size_bytes)


def _is_identifier_column(name: str) -> bool:
    norm = canonical_header(name)
    tokens = set(norm.split())
    if tokens & {"id", "sku", "code", "zip", "postal", "pincode", "phone", "mobile", "barcode", "invoice", "receipt"}:
        return True
    return any(tok in norm for tok in ("order no", "order number", "pin code", "account no", "account number"))


def _deduplicate_columns(columns: Iterable[Any]) -> tuple[list[str], list[str]]:
    """Ensure unique column names while reporting duplicates clearly."""
    seen: dict[str, int] = {}
    clean_cols: list[str] = []
    warnings: list[str] = []

    for idx, col in enumerate(columns):
        raw_name = str(col).strip() if col is not None and str(col).strip() != "" else f"Unnamed_{idx + 1}"
        # Keep original text if non-empty, only collapse nothing unless empty
        if col is not None and str(col) != "" and str(col).strip() != "":
            raw_name = str(col)
        if raw_name in seen:
            seen[raw_name] += 1
            new_name = f"{raw_name}_dup{seen[raw_name]}"
            warnings.append(
                f"Duplicate column header '{raw_name}' was renamed to '{new_name}' to prevent overwriting data."
            )
            clean_cols.append(new_name)
        else:
            seen[raw_name] = 0
            clean_cols.append(raw_name)

    return clean_cols, warnings


def _find_duplicate_non_empty_headers(raw_header_row: Iterable[Any] | None) -> bool:
    """Return True only when two or more non-empty header cells share the same label."""
    if not raw_header_row:
        return False
    seen: set[str] = set()
    for val in raw_header_row:
        if val is None or str(val).strip() == "":
            continue
        key = str(val)
        if key in seen:
            return True
        seen.add(key)
    return False


def _detect_excel_header_row(ws, max_scan_rows: int = 25) -> int:
    """Return 0-indexed header row for an OpenPyXL worksheet.

    Keeps row 0 when row 1 already contains >= 2 non-empty values.
    Otherwise scans the top rows to locate formatted tables beneath title banners.
    """
    row_counts: list[tuple[int, int, int]] = []
    limit = min(ws.max_row or 0, max_scan_rows)
    if limit == 0:
        return 0

    for idx, row in enumerate(ws.iter_rows(min_row=1, max_row=limit, values_only=True)):
        non_empty = [v for v in row if v is not None and str(v).strip() != ""]
        str_count = sum(1 for v in non_empty if isinstance(v, str))
        row_counts.append((idx, len(non_empty), str_count))

    if row_counts and row_counts[0][1] >= 2:
        return 0

    max_non_empty = max((count for _, count, _ in row_counts), default=0)
    if max_non_empty < 2:
        return 0

    candidates = [item for item in row_counts if item[1] >= max(2, int(max_non_empty * 0.8))]
    candidates.sort(key=lambda item: (-item[1], -item[2], item[0]))
    best_width = candidates[0][1]
    same_width = [idx for idx, count, _ in row_counts if count == best_width]
    return min(same_width) if same_width else candidates[0][0]


def _drop_completely_empty_columns(df: pd.DataFrame) -> tuple[pd.DataFrame, int]:
    """Remove unnamed/blank margin columns where every cell is empty."""
    cols_to_drop: list[str] = []
    for col in df.columns:
        col_str = str(col)
        is_unnamed = col_str.startswith("Unnamed:") or col_str.strip() == ""
        series = df[col]
        all_empty = bool(
            (series.isna() | series.map(lambda v: isinstance(v, str) and v.strip() == "")).all()
        )
        if is_unnamed and all_empty:
            cols_to_drop.append(col)
    if not cols_to_drop:
        return df, 0
    return df.drop(columns=cols_to_drop), len(cols_to_drop)


def _detect_csv_delimiter(sample_text: str) -> str:
    """Detect the most likely CSV delimiter using csv.Sniffer with frequency fallback."""
    head = "\n".join(sample_text.splitlines()[:25])
    try:
        dialect = csv.Sniffer().sniff(head, delimiters="".join(CSV_DELIMITERS))
        if dialect.delimiter in CSV_DELIMITERS:
            return dialect.delimiter
    except csv.Error:
        pass
    counts = {d: head.count(d) for d in CSV_DELIMITERS}
    best = max(counts, key=lambda d: counts[d])
    return best if counts[best] > 0 else ","


def _check_xlsx_safety(file_bytes: bytes, file_name: str) -> str | None:
    """Perform basic zip-container validation without executing macros."""
    try:
        with zipfile.ZipFile(io.BytesIO(file_bytes), "r") as zf:
            names = zf.namelist()
            if not any(n.startswith("xl/") for n in names):
                return f"'{file_name}' is not a valid Excel OpenXML workbook."
            # Guard against extreme decompression ratios (zip bomb protection)
            total_uncompressed = sum(info.file_size for info in zf.infolist())
            compressed_size = max(len(file_bytes), 1)
            if total_uncompressed > 250 * 1024 * 1024 or (
                compressed_size > 1024 and total_uncompressed / compressed_size > 200
            ):
                return f"'{file_name}' exceeded safe decompression limits and was rejected."
    except zipfile.BadZipFile:
        return f"'{file_name}' appears corrupted or is not a valid .xlsx workbook."
    except Exception as exc:
        logger.warning("ZIP validation failed for file suffix=%s: %s", Path(file_name).suffix, type(exc).__name__)
        return f"Could not validate workbook structure for '{file_name}'."
    return None


def get_excel_sheet_names(file_bytes: bytes, file_name: str) -> tuple[list[str], str | None]:
    """Return Excel worksheet names safely without loading full sheet contents."""
    suffix = Path(file_name).suffix.lower()
    if suffix == ".xls":
        return [], (
            "Legacy .xls files are not supported by OpenPyXL. "
            "Please save the workbook as .xlsx or .csv and upload it again."
        )
    if suffix not in {".xlsx", ".xlsm"}:
        return [], None

    safety_err = _check_xlsx_safety(file_bytes, file_name)
    if safety_err:
        return [], safety_err

    try:
        with pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl") as xl:
            names = list(xl.sheet_names)[:MAX_SHEETS_SCANNED_PER_FILE]
            return names, None
    except Exception as exc:
        logger.warning("Failed to list sheets: %s", type(exc).__name__)
        return [], f"Unable to open Excel workbook '{file_name}': the file may be encrypted or corrupted."


def _attach_metadata(df: pd.DataFrame, source_name: str, sheet_name: str | None) -> pd.DataFrame:
    """Attach internal source tracking metadata without mutating existing columns."""
    out = df.copy()
    out[META_SOURCE_FILE] = source_name
    out[META_SOURCE_SHEET] = sheet_name or "CSV"
    return out


def _preserve_excel_id_columns(df: pd.DataFrame, ws, header_idx: int) -> pd.DataFrame:
    """Ensure identifier columns read from Excel keep string representation where stored as text."""
    out = df.copy()
    for col in list(out.columns):
        if _is_identifier_column(str(col)) and not pd.api.types.is_string_dtype(out[col]):
            if pd.api.types.is_integer_dtype(out[col]):
                out[col] = out[col].astype(str)
            elif pd.api.types.is_float_dtype(out[col]):
                # Convert clean whole numbers (e.g. 1001.0) to "1001" while preserving NaN
                out[col] = out[col].map(
                    lambda v: None
                    if pd.isna(v)
                    else (str(int(v)) if float(v).is_integer() else str(v))
                )
    return out


def load_uploaded_file(
    file_bytes: bytes,
    file_name: str,
    sheet_name: str | None = None,
    auto_detect_header: bool = True,
    header_row: int | None = None,
    csv_options: CSVLoadOptions | None = None,
    max_file_size_mb: int = MAX_FILE_SIZE_MB,
    include_metadata: bool = False,
) -> LoadedTable:
    """Safely load a CSV or Excel file from bytes into a LoadedTable.

    Preserves raw data values (strings, blanks, negative values, leading zeros).
    Macros are never executed; OpenPyXL reads cell values strictly in data-only mode.
    """
    suffix = Path(file_name).suffix.lower()
    size_bytes = len(file_bytes) if file_bytes else 0
    file_hash = sha256_bytes(file_bytes) if file_bytes else ""
    warnings: list[str] = []
    info_notes: list[str] = []

    if not file_bytes:
        return LoadedTable(
            source_name=file_name,
            sheet_name=sheet_name,
            df=pd.DataFrame(),
            row_count=0,
            col_count=0,
            file_size_bytes=0,
            file_hash=file_hash,
            error="The file is empty (0 bytes).",
        )

    if size_bytes > max_file_size_mb * 1024 * 1024:
        return LoadedTable(
            source_name=file_name,
            sheet_name=sheet_name,
            df=pd.DataFrame(),
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            error=f"File size ({format_file_size(size_bytes)}) exceeds the {max_file_size_mb} MB limit.",
        )

    if suffix == ".xls":
        return LoadedTable(
            source_name=file_name,
            sheet_name=sheet_name,
            df=pd.DataFrame(),
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            error="Legacy .xls files are not supported. Please re-save as .xlsx or .csv and upload again.",
        )

    if suffix not in SUPPORTED_EXTENSIONS:
        return LoadedTable(
            source_name=file_name,
            sheet_name=sheet_name,
            df=pd.DataFrame(),
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            error=f"Unsupported file format '{suffix or 'unknown'}'. Upload .xlsx, .xlsm, or .csv files.",
        )

    if suffix == ".csv":
        return _load_csv(
            file_bytes=file_bytes,
            file_name=file_name,
            size_bytes=size_bytes,
            file_hash=file_hash,
            csv_options=csv_options or CSVLoadOptions(),
            include_metadata=include_metadata,
        )

    return _load_excel(
        file_bytes=file_bytes,
        file_name=file_name,
        size_bytes=size_bytes,
        file_hash=file_hash,
        sheet_name=sheet_name,
        auto_detect_header=auto_detect_header,
        header_row=header_row,
        include_metadata=include_metadata,
    )


def _load_csv(
    file_bytes: bytes,
    file_name: str,
    size_bytes: int,
    file_hash: str,
    csv_options: CSVLoadOptions,
    include_metadata: bool,
) -> LoadedTable:
    warnings: list[str] = []
    info_notes: list[str] = []

    encodings_to_try = (csv_options.encoding,) if csv_options.encoding else CSV_ENCODINGS
    decoded_text: str | None = None
    encoding_used: str | None = None
    last_err: Exception | None = None

    for enc in encodings_to_try:
        try:
            decoded_text = file_bytes.decode(enc)
            encoding_used = enc
            break
        except (UnicodeDecodeError, LookupError) as exc:
            last_err = exc

    if decoded_text is None:
        return LoadedTable(
            source_name=file_name,
            sheet_name=None,
            df=pd.DataFrame(),
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            error=f"Could not decode text encoding ({last_err}). Try selecting an encoding manually.",
        )

    if encoding_used not in ("utf-8", "utf-8-sig"):
        warnings.append(f"Loaded using fallback text encoding '{encoding_used}'.")

    delimiter = csv_options.delimiter or _detect_csv_delimiter(decoded_text)
    if delimiter != ",":
        label_map = {";": "semicolon", "\t": "tab", "|": "pipe"}
        info_notes.append(f"Detected {label_map.get(delimiter, repr(delimiter))} delimiter.")

    try:
        first_row = next(csv.reader(io.StringIO(decoded_text), delimiter=delimiter), None)
    except csv.Error as exc:
        return LoadedTable(
            source_name=file_name,
            sheet_name=None,
            df=pd.DataFrame(),
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            encoding_used=encoding_used,
            delimiter_used=delimiter,
            error=f"Could not parse CSV header row: {exc}",
        )

    if not first_row or all(str(cell).strip() == "" for cell in first_row):
        return LoadedTable(
            source_name=file_name,
            sheet_name=None,
            df=pd.DataFrame(),
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            encoding_used=encoding_used,
            delimiter_used=delimiter,
            error="The CSV file contains no readable column headers or rows.",
        )

    has_dup_headers = _find_duplicate_non_empty_headers(first_row)
    dedup_cols, dup_warnings = _deduplicate_columns(first_row)

    # Force identifier-like columns to string dtype so leading zeros (e.g., 00421) survive import.
    id_dtype = {col: str for col in dedup_cols if _is_identifier_column(col)}

    try:
        if has_dup_headers:
            df = pd.read_csv(
                io.StringIO(decoded_text),
                sep=delimiter,
                header=0,
                names=dedup_cols,
                dtype=id_dtype or None,
                keep_default_na=True,
            )
            warnings.extend(dup_warnings)
        else:
            df = pd.read_csv(
                io.StringIO(decoded_text),
                sep=delimiter,
                dtype=id_dtype or None,
                keep_default_na=True,
            )
            cols, extra_dups = _deduplicate_columns(df.columns)
            df.columns = cols
            warnings.extend(extra_dups)
    except pd.errors.EmptyDataError:
        return LoadedTable(
            source_name=file_name,
            sheet_name=None,
            df=pd.DataFrame(),
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            error="The CSV file contains no readable data.",
        )
    except Exception as exc:
        logger.warning("CSV parse error (%s): %s", file_name, type(exc).__name__)
        return LoadedTable(
            source_name=file_name,
            sheet_name=None,
            df=pd.DataFrame(),
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            error=f"Could not parse CSV file: {exc}",
        )

    if df.shape[1] == 0:
        return LoadedTable(
            source_name=file_name,
            sheet_name=None,
            df=df,
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            error="The CSV file has no columns.",
        )

    if df.empty:
        warnings.append("File contains column headers but 0 data rows.")

    if include_metadata:
        df = _attach_metadata(df, file_name, "CSV")

    return LoadedTable(
        source_name=file_name,
        sheet_name=None,
        df=df,
        row_count=int(df.shape[0]),
        col_count=int(df.shape[1] - (2 if include_metadata else 0)),
        file_size_bytes=size_bytes,
        file_hash=file_hash,
        available_sheets=[],
        encoding_used=encoding_used,
        delimiter_used=delimiter,
        header_row_1based=1,
        warnings=warnings,
        info_notes=info_notes,
    )


def _load_excel(
    file_bytes: bytes,
    file_name: str,
    size_bytes: int,
    file_hash: str,
    sheet_name: str | None,
    auto_detect_header: bool,
    header_row: int | None,
    include_metadata: bool,
) -> LoadedTable:
    warnings: list[str] = []
    info_notes: list[str] = []

    safety_err = _check_xlsx_safety(file_bytes, file_name)
    if safety_err:
        return LoadedTable(
            source_name=file_name,
            sheet_name=sheet_name,
            df=pd.DataFrame(),
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            error=safety_err,
        )

    try:
        if Path(file_name).suffix.lower() == ".xlsm":
            info_notes.append("Macro-enabled workbook loaded in safe data-only mode (macros are never executed).")

        with pd.ExcelFile(io.BytesIO(file_bytes), engine="openpyxl") as xl:
            available_sheets = list(xl.sheet_names)
            if not available_sheets:
                return LoadedTable(
                    source_name=file_name,
                    sheet_name=None,
                    df=pd.DataFrame(),
                    row_count=0,
                    col_count=0,
                    file_size_bytes=size_bytes,
                    file_hash=file_hash,
                    error="The Excel workbook has no worksheets.",
                )

            selected_sheet = sheet_name if sheet_name in available_sheets else available_sheets[0]
            if sheet_name and sheet_name not in available_sheets:
                warnings.append(
                    f"Requested sheet '{sheet_name}' was not found; loaded '{selected_sheet}' instead."
                )

            ws = xl.book[selected_sheet]
            if header_row is not None:
                effective_header_idx = max(0, int(header_row))
            elif auto_detect_header:
                effective_header_idx = _detect_excel_header_row(ws)
            else:
                effective_header_idx = 0

            raw_header_row = next(
                ws.iter_rows(
                    min_row=effective_header_idx + 1,
                    max_row=effective_header_idx + 1,
                    values_only=True,
                ),
                None,
            )

            # Determine ID-like columns to preserve leading zeros during read.
            id_dtype: dict[str, Any] = {}
            if raw_header_row:
                for col_val in raw_header_row:
                    if col_val is not None and _is_identifier_column(str(col_val)):
                        id_dtype[str(col_val)] = str

            df = pd.read_excel(
                xl,
                sheet_name=selected_sheet,
                header=effective_header_idx,
                dtype=id_dtype or None,
                engine="openpyxl",
            )

            if _find_duplicate_non_empty_headers(raw_header_row):
                trimmed = list(raw_header_row or [])
                while trimmed and (trimmed[-1] is None or str(trimmed[-1]).strip() == ""):
                    trimmed.pop()
                if len(trimmed) == df.shape[1]:
                    dedup_cols, dup_warnings = _deduplicate_columns(trimmed)
                    df.columns = dedup_cols
                    warnings.extend(dup_warnings)
                elif raw_header_row and len(raw_header_row) == df.shape[1]:
                    dedup_cols, dup_warnings = _deduplicate_columns(raw_header_row)
                    df.columns = dedup_cols
                    warnings.extend(dup_warnings)

            dropped_empty_cols = 0
            if auto_detect_header and header_row is None:
                df, dropped_empty_cols = _drop_completely_empty_columns(df)

            dropped_empty_rows = 0
            if auto_detect_header and header_row is None and not df.empty:
                is_empty_row = df.isna().all(axis=1)
                if is_empty_row.any():
                    dropped_empty_rows = int(is_empty_row.sum())
                    df = df.loc[~is_empty_row].reset_index(drop=True)

            df = _preserve_excel_id_columns(df, ws, effective_header_idx)

            if effective_header_idx > 0 or dropped_empty_cols > 0 or dropped_empty_rows > 0:
                parts: list[str] = []
                if effective_header_idx > 0:
                    parts.append(f"detected header at row {effective_header_idx + 1}")
                if dropped_empty_cols > 0:
                    parts.append(f"skipped {dropped_empty_cols} empty margin column(s)")
                if dropped_empty_rows > 0:
                    parts.append(f"skipped {dropped_empty_rows} blank row(s)")
                info_notes.append("Formatted sheet layout: " + ", ".join(parts) + ".")
    except Exception as exc:
        logger.warning("Excel read error (%s): %s", file_name, type(exc).__name__)
        return LoadedTable(
            source_name=file_name,
            sheet_name=sheet_name,
            df=pd.DataFrame(),
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            error=f"Could not read Excel workbook: {exc}",
        )

    if df.shape[1] == 0:
        return LoadedTable(
            source_name=file_name,
            sheet_name=selected_sheet,
            df=df,
            row_count=0,
            col_count=0,
            file_size_bytes=size_bytes,
            file_hash=file_hash,
            available_sheets=available_sheets,
            error=f"Worksheet '{selected_sheet}' is empty (no columns found).",
        )

    cols, extra_dup_warnings = _deduplicate_columns(df.columns)
    df.columns = cols
    warnings.extend(extra_dup_warnings)

    if df.empty:
        warnings.append(f"Worksheet '{selected_sheet}' contains headers but 0 data rows.")

    business_col_count = int(df.shape[1])
    if include_metadata:
        df = _attach_metadata(df, file_name, selected_sheet)

    return LoadedTable(
        source_name=file_name,
        sheet_name=selected_sheet,
        df=df,
        row_count=int(df.shape[0]),
        col_count=business_col_count,
        file_size_bytes=size_bytes,
        file_hash=file_hash,
        available_sheets=available_sheets,
        header_row_1based=effective_header_idx + 1,
        warnings=warnings,
        info_notes=info_notes,
    )


def merge_tables(
    tables: Sequence[LoadedTable],
    include_all_columns: bool = True,
    normalize_headers: bool = False,
    reference_columns: Sequence[str] | None = None,
    attach_source_metadata: bool = True,
    add_visible_source_column: bool = False,
) -> tuple[pd.DataFrame, list[str]]:
    """Merge valid LoadedTables without mutating originals.

    Always tags rows internally with _sf_source_file / _sf_source_sheet / _sf_row_uid
    when attach_source_metadata=True, keeping duplicate detection independent of metadata.
    """
    valid_tables = [t for t in tables if t.is_valid]
    notes: list[str] = []

    if not valid_tables:
        return pd.DataFrame(), ["No valid files available to combine."]

    canonical_map: dict[str, str] = {}
    if normalize_headers:
        seed_cols = list(reference_columns) if reference_columns else list(valid_tables[0].df.columns)
        for col in seed_cols:
            if col in (META_SOURCE_FILE, META_SOURCE_SHEET, META_ROW_UID):
                continue
            cleaned = " ".join(str(col).replace("\n", " ").strip().split())
            canonical_map.setdefault(canonical_header(cleaned), cleaned)

    frames: list[pd.DataFrame] = []
    for table in valid_tables:
        frame = table.df.copy()

        # Drop any pre-existing internal metadata so we set clean canonical values.
        for meta_col in (META_SOURCE_FILE, META_SOURCE_SHEET, META_ROW_UID):
            if meta_col in frame.columns:
                frame = frame.drop(columns=[meta_col])

        if normalize_headers:
            renamed: dict[str, str] = {}
            for col in frame.columns:
                cleaned = " ".join(str(col).replace("\n", " ").strip().split())
                key = canonical_header(cleaned)
                if key not in canonical_map:
                    canonical_map[key] = cleaned
                renamed[col] = canonical_map[key]
            frame = frame.rename(columns=renamed)
            if frame.columns.duplicated().any():
                cols, dup_warn = _deduplicate_columns(frame.columns)
                frame.columns = cols
                notes.extend(dup_warn)

        if add_visible_source_column:
            src_label = table.source_name
            if table.sheet_name:
                src_label = f"{table.source_name} [{table.sheet_name}]"
            col_name = "Source File" if "Source File" not in frame.columns else "_Source_File"
            frame[col_name] = src_label

        if attach_source_metadata:
            frame[META_SOURCE_FILE] = table.source_name
            frame[META_SOURCE_SHEET] = table.sheet_name or "CSV"

        frames.append(frame)

    if not include_all_columns and frames:
        meta_set = {META_SOURCE_FILE, META_SOURCE_SHEET, META_ROW_UID}
        biz_lists = [[c for c in f.columns if c not in meta_set] for f in frames]
        shared = [c for c in biz_lists[0] if all(c in b for b in biz_lists[1:])]
        if not shared:
            return pd.DataFrame(), [
                "No shared columns exist across all selected files. "
                "Enable 'Keep extra columns' or normalize column names."
            ]
        dropped = sorted(set().union(*(set(b) for b in biz_lists)) - set(shared))
        if dropped:
            notes.append(f"Excluded non-shared columns: {', '.join(dropped)}")
        keep_cols = shared + ([META_SOURCE_FILE, META_SOURCE_SHEET] if attach_source_metadata else [])
        frames = [f[[c for c in keep_cols if c in f.columns]] for f in frames]

    merged = pd.concat(frames, ignore_index=True, sort=False)
    if attach_source_metadata:
        merged[META_ROW_UID] = range(1, len(merged) + 1)

    biz_cols = len([c for c in merged.columns if c not in {META_SOURCE_FILE, META_SOURCE_SHEET, META_ROW_UID}])
    notes.append(
        f"Combined {len(valid_tables)} file(s)/sheet(s) into {len(merged):,} row(s) × {biz_cols} column(s)."
    )
    return merged, notes
