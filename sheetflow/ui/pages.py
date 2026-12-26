"""Page renderers for all seven SheetFlow navigation destinations."""

from __future__ import annotations

import html
import json
from datetime import datetime
from typing import Any, Callable, List, Optional

import altair as alt
import pandas as pd
import streamlit as st

from config import (
    APP_HERO_DESCRIPTION,
    APP_HERO_HEADLINE,
    APP_NAME,
    APP_TAGLINE,
    CSV_DELIMITERS,
    CSV_ENCODINGS,
    CURRENCIES,
    DEFAULT_CURRENCY_CODE,
    DEFAULT_LOW_STOCK_THRESHOLD,
    DEFAULT_PREVIEW_PAGE_SIZE,
    MAX_FILE_SIZE_MB,
    MAX_FILES_PER_WORKSPACE,
    MAX_PREVIEW_ROWS_HARD_LIMIT,
    META_SOURCE_FILE,
    META_SOURCE_SHEET,
    SUPPORTED_EXTENSIONS,
)
from sheetflow.analytics import (
    DashboardFilters,
    apply_dashboard_filters,
    compute_analytics,
)
from sheetflow.cleaning import (
    CleaningStep,
    convert_column_type_step,
    filter_rows_step,
    handle_missing_values_step,
    normalize_case_step,
    remove_columns_step,
    remove_duplicates_step,
    rename_column_step,
    standardize_numeric_step,
    trim_whitespace_step,
)
from sheetflow.demo import DEMO_DIR, load_demo_bytes
from sheetflow.ingestion import (
    CSVLoadOptions,
    LoadedTable,
    get_excel_sheet_names,
    load_uploaded_file,
    merge_tables,
)
from sheetflow.insights import generate_insights
from sheetflow.mapping import (
    MAPPING_ROLES,
    ColumnMapping,
    build_default_mapping,
    suggest_column_mappings,
)
from sheetflow.reports import (
    ReportOptions,
    build_executive_report,
    build_simple_excel_dataset,
)
from sheetflow.ui.components import (
    render_contact_action,
    render_info_card,
    render_insight_row,
    render_kpi_card,
    render_privacy_notice,
    render_topbar,
    render_workflow_stepper,
)
from sheetflow.ui.styles import svg_icon
from sheetflow.utils import (
    format_currency,
    format_file_size,
    format_percent,
    get_business_columns,
    get_currency,
    parse_dates_safe,
    prepare_df_for_display,
    safe_filename,
    sanitize_dataframe_for_csv,
    sha256_bytes,
)
from sheetflow.validation import (
    build_column_profile,
    detect_category_variants,
    identify_invalid_values,
    inspect_duplicates,
    inspect_missing_values,
    validate_tables,
)


def _has_active_data() -> bool:
    df = st.session_state.get("active_df")
    return df is not None and not df.empty


def _active_workflow_progress() -> tuple[int, int]:
    if not st.session_state.get("raw_files"):
        return 0, 0
    if not _has_active_data():
        return 1, 1
    if st.session_state.get("cleaning_history"):
        return 3, 3
    if st.session_state.get("mapping_confirmed"):
        return 4, 4
    return 2, 2


def _workspace_pills() -> list[tuple[str, str]]:
    pills: list[tuple[str, str]] = []
    if st.session_state.get("is_demo"):
        pills.append(("Demo Workspace", "info"))
    if _has_active_data():
        hist = st.session_state.get("cleaning_history", [])
        if hist:
            pills.append((f"Cleaned ({len(hist)} step{'s' if len(hist) != 1 else ''})", "ok"))
        else:
            pills.append(("Original Data Preserved", "ok"))
        pills.append((f"{len(st.session_state['active_df']):,} rows", ""))
    else:
        pills.append(("Session-Based Processing", ""))
    return pills


def _load_demo_into_session() -> None:
    sales_files, exp_bytes, inv_bytes = load_demo_bytes()
    raw_files: dict[str, dict[str, Any]] = {}
    for name, b in sales_files:
        raw_files[name] = {
            "name": name,
            "bytes": b,
            "size": len(b),
            "hash": sha256_bytes(b),
            "sheet": None,
            "header_row": None,
            "encoding": None,
            "delimiter": None,
        }
    st.session_state["workspace_name"] = "Verdant Home & Supply Co. (Demo)"
    st.session_state["raw_files"] = raw_files
    st.session_state["expenses_file"] = (
        {"name": "verdant_operating_expenses_q4.xlsx", "bytes": exp_bytes} if exp_bytes else None
    )
    st.session_state["inventory_file"] = (
        {"name": "verdant_inventory_snapshot.xlsx", "bytes": inv_bytes} if inv_bytes else None
    )
    st.session_state["is_demo"] = True
    st.session_state["currency_code"] = "INR"
    st.session_state["business_name"] = "Verdant Home & Supply Co."
    st.session_state["schema_mode"] = "Allow different columns (keep all files)"
    st.session_state["normalize_headers"] = True
    st.session_state["mapping_confirmed"] = True
    st.session_state["ingest_signature"] = None
    st.session_state.pop("ws_schema_mode_radio", None)
    st.session_state.pop("pending_rebuild_changes", None)
    st.session_state.pop("custom_required_cols", None)
    _rebuild_workspace_data()
    # Map Delhi's renamed headers cleanly if needed via normalized merge; ensure column mapping auto-detects
    df = st.session_state.get("active_df")
    if df is not None and not df.empty:
        st.session_state["column_mapping"] = build_default_mapping(get_business_columns(df))


def _load_optional_aux_df(file_info: Optional[dict[str, Any]]) -> Optional[pd.DataFrame]:
    if not file_info:
        return None
    tbl = load_uploaded_file(file_info["bytes"], file_info["name"], auto_detect_header=True)
    return tbl.df if tbl.is_valid and not tbl.df.empty else None


def _align_demo_branch_aliases(tables: List[LoadedTable]) -> List[LoadedTable]:
    """Ensure demo users immediately see unified columns only when header normalization is active."""
    return tables


def _rebuild_workspace_data() -> None:
    """Ingest current raw_files, validate, merge, and reset cleaning state."""
    raw_files: dict[str, dict[str, Any]] = st.session_state.get("raw_files", {})
    auto_detect = st.session_state.get("auto_detect_header", True)
    schema_mode = st.session_state.get("schema_mode", "Same columns as the first file")
    strict_headers = st.session_state.get("strict_headers", True)
    include_extra = st.session_state.get("include_extra_cols", True)
    normalize_headers = st.session_state.get("normalize_headers", False)
    custom_req = st.session_state.get("custom_required_cols", [])

    tables: List[LoadedTable] = []
    for fname, info in raw_files.items():
        csv_opts = CSVLoadOptions(encoding=info.get("encoding"), delimiter=info.get("delimiter"))
        hdr_override = info.get("header_row")
        tbl = load_uploaded_file(
            file_bytes=info["bytes"],
            file_name=fname,
            sheet_name=info.get("sheet"),
            auto_detect_header=auto_detect if hdr_override is None else False,
            header_row=(hdr_override - 1) if hdr_override else None,
            csv_options=csv_opts,
            max_file_size_mb=MAX_FILE_SIZE_MB,
        )
        # Apply common alias alignment strictly when demo workspace is active and user opted into normalize_headers
        if st.session_state.get("is_demo") and normalize_headers and tbl.is_valid:
            tbl.df = tbl.df.rename(
                columns={"Client": "Customer Name", "Total Amount": "Revenue", "Invoice Date": "Order Date"}
            )
            tbl.col_count = len(get_business_columns(tbl.df))
        tables.append(tbl)

    if schema_mode == "Choose required columns myself":
        req_cols: Optional[List[str]] = list(custom_req)
    elif schema_mode == "Allow different columns (keep all files)":
        req_cols = []
    else:
        req_cols = None

    validations = validate_tables(
        tables,
        required_columns=req_cols,
        match_case_and_whitespace=strict_headers and not normalize_headers,
    )
    mergeable = [t for t, v in zip(tables, validations) if t.is_valid and v.can_merge]

    if mergeable:
        merged, merge_notes = merge_tables(
            mergeable,
            include_all_columns=include_extra,
            normalize_headers=normalize_headers,
            reference_columns=req_cols if req_cols else None,
            attach_source_metadata=True,
            add_visible_source_column=False,
        )
    else:
        merged = pd.DataFrame()
        merge_notes = ["No valid files available to combine."]

    st.session_state["loaded_tables"] = tables
    st.session_state["validation_results"] = validations
    st.session_state["merge_notes"] = merge_notes
    st.session_state["original_df"] = merged.copy()
    st.session_state["active_df"] = merged.copy()
    st.session_state["undo_stack"] = []
    st.session_state["cleaning_history"] = []
    st.session_state["duplicates_removed_flag"] = False
    st.session_state["expenses_df"] = _load_optional_aux_df(st.session_state.get("expenses_file"))
    st.session_state["inventory_df"] = _load_optional_aux_df(st.session_state.get("inventory_file"))

    if not merged.empty:
        st.session_state["column_mapping"] = build_default_mapping(get_business_columns(merged))
    else:
        st.session_state["column_mapping"] = ColumnMapping()

    # Track signature to avoid unnecessary re-ingestion on unrelated reruns.
    sig = json.dumps(
        {
            "files": [(k, v["hash"], v.get("sheet"), v.get("header_row"), v.get("encoding"), v.get("delimiter")) for k, v in raw_files.items()],
            "exp": st.session_state.get("expenses_file", {}).get("name") if st.session_state.get("expenses_file") else None,
            "inv": st.session_state.get("inventory_file", {}).get("name") if st.session_state.get("inventory_file") else None,
            "auto": auto_detect,
            "mode": schema_mode,
            "strict": strict_headers,
            "extra": include_extra,
            "norm": normalize_headers,
            "req": custom_req,
        },
        sort_keys=True,
    )
    st.session_state["ingest_signature"] = sig


def _push_cleaning_snapshot(prev_df: pd.DataFrame, new_df: pd.DataFrame, step: CleaningStep) -> None:
    undo_stack: list = st.session_state.get("undo_stack", [])
    undo_stack.append(prev_df.copy())
    # Keep last 15 snapshots to bound memory safely.
    if len(undo_stack) > 15:
        undo_stack.pop(0)
    st.session_state["undo_stack"] = undo_stack

    history: list[CleaningStep] = st.session_state.get("cleaning_history", [])
    history.append(step)
    st.session_state["cleaning_history"] = history
    st.session_state["active_df"] = new_df
    if step.operation == "Remove Duplicates" and step.affected_rows > 0:
        st.session_state["duplicates_removed_flag"] = True


def _get_mapping() -> ColumnMapping:
    m = st.session_state.get("column_mapping")
    if isinstance(m, ColumnMapping):
        return m
    df = st.session_state.get("active_df")
    if df is not None and not df.empty:
        built = build_default_mapping(get_business_columns(df))
        st.session_state["column_mapping"] = built
        return built
    return ColumnMapping()


def _apply_chart_theme(chart: alt.Chart, dark_mode: bool) -> alt.Chart:
    """Ensure Altair charts have crisp readable axes, labels, and grids in both light and dark modes."""
    label_color = "#CBD5E1" if dark_mode else "#334155"
    title_color = "#E2E8F0" if dark_mode else "#0F172A"
    grid_color = "#263244" if dark_mode else "#E2E8F0"
    axis_color = "#475569" if dark_mode else "#CBD5E1"
    return (
        chart.properties(background="transparent")
        .configure_view(stroke=None)
        .configure_axis(
            labelColor=label_color,
            titleColor=title_color,
            gridColor=grid_color,
            domainColor=axis_color,
            tickColor=axis_color,
            labelFontSize=11,
            titleFontSize=12,
        )
    )


def _make_currency_bar_chart(
    df: pd.DataFrame,
    cat_col: str,
    val_col: str,
    symbol: str,
    horizontal: bool = True,
    color: str = "#059669",
    height: int = 270,
    dark_mode: bool = False,
) -> alt.Chart:
    chart_df = df.head(12).copy()
    if horizontal:
        chart = (
            alt.Chart(chart_df)
            .mark_bar(color=color, cornerRadiusEnd=4)
            .encode(
                x=alt.X(f"{val_col}:Q", title=f"{val_col} ({symbol})"),
                y=alt.Y(f"{cat_col}:N", sort="-x", title=None),
                tooltip=[
                    alt.Tooltip(f"{cat_col}:N", title=cat_col),
                    alt.Tooltip(f"{val_col}:Q", format=",.2f", title=f"{val_col} ({symbol})"),
                ],
            )
            .properties(height=max(height, len(chart_df) * 27))
        )
    else:
        chart = (
            alt.Chart(chart_df)
            .mark_bar(color=color, cornerRadiusTopLeft=4, cornerRadiusTopRight=4)
            .encode(
                x=alt.X(f"{cat_col}:N", sort="-y", title=None),
                y=alt.Y(f"{val_col}:Q", title=f"{val_col} ({symbol})"),
                tooltip=[
                    alt.Tooltip(f"{cat_col}:N", title=cat_col),
                    alt.Tooltip(f"{val_col}:Q", format=",.2f", title=f"{val_col} ({symbol})"),
                ],
            )
            .properties(height=height)
        )
    return _apply_chart_theme(chart, dark_mode)


# =====================================================================
# PAGE 1: OVERVIEW (Landing Page + Active Workspace Summary)
# =====================================================================
def render_overview_page(navigate: Callable[[str], None]) -> None:
    if not _has_active_data():
        render_topbar(APP_NAME, APP_TAGLINE, [("Ready", "ok"), ("Session-Based Processing", "")])
        st.markdown(
            f"""
            <div class="sf-hero">
                <span class="sf-pill sf-pill-ok">{svg_icon("shield", "currentColor", 13)} Privacy-First Spreadsheet Automation</span>
                <h1 class="sf-hero-title">{html.escape(APP_HERO_HEADLINE)}</h1>
                <p class="sf-hero-desc">{html.escape(APP_HERO_DESCRIPTION)}</p>
            </div>
            """,
            unsafe_allow_html=True,
        )

        cta1, cta2, _ = st.columns([1.15, 1.15, 2.2])
        with cta1:
            if st.button("Upload Your Files", type="primary", width="stretch"):
                navigate("New Workspace")
        with cta2:
            if st.button("Try Demo Dataset", width="stretch"):
                _load_demo_into_session()
                st.rerun()

        render_workflow_stepper(completed_count=0, active_index=0)

        c1, c2, c3 = st.columns(3)
        with c1:
            render_info_card(
                "Clean & Auditable",
                "Original records remain untouched until you explicitly approve a cleaning step. Every change supports preview, undo, and history tracking.",
                "shield",
            )
        with c2:
            render_info_card(
                "Smart Business Analytics",
                "Auto-suggests column mappings for sales, cost, expenses, payments, and inventory. Unavailable metrics are clearly labeled instead of guessed.",
                "chart",
            )
        with c3:
            render_info_card(
                "Client-Ready Excel Reports",
                "Generates formatted OpenPyXL workbooks with Executive Summary, Excel Tables, INR/multi-currency formatting, charts, and formula-injection safety.",
                "download",
            )

        st.markdown("#### Supported Formats & Practical Limits")
        l1, l2 = st.columns(2)
        with l1:
            st.markdown(
                f"""
                - **Excel Workbooks:** `.xlsx`, `.xlsm` (data-only; macros never run)
                - **CSV Files:** `.csv` with encoding & delimiter detection/override
                - **Multi-sheet support:** Select worksheets and auto-detect header rows
                """
            )
        with l2:
            st.markdown(
                f"""
                - **Recommended limits:** Up to {MAX_FILE_SIZE_MB} MB per file, {MAX_FILES_PER_WORKSPACE} files/workspace
                - **Legacy `.xls`:** Not supported directly — re-save as `.xlsx` or `.csv`
                - **No external APIs:** Deterministic calculations only
                """
            )
        render_privacy_notice()
        render_contact_action()
        return

    # Active workspace overview
    df = st.session_state["active_df"]
    orig_df = st.session_state["original_df"]
    currency_code = st.session_state.get("currency_code", DEFAULT_CURRENCY_CODE)
    mapping = _get_mapping()
    missing_summary, _ = inspect_missing_values(df)
    missing_total = int(missing_summary["Missing Count"].sum()) if not missing_summary.empty else 0
    dup_info = inspect_duplicates(df, order_id_col=mapping.order_id)
    analytics = compute_analytics(
        df,
        mapping,
        expenses_df=st.session_state.get("expenses_df"),
        inventory_df=st.session_state.get("inventory_df"),
    )
    insights = generate_insights(analytics, dup_info, currency_code, missing_total)

    render_topbar(
        st.session_state.get("workspace_name", "Workspace Overview"),
        "Workspace overview — review status, data quality, and key highlights.",
        _workspace_pills(),
    )
    done_cnt, act_idx = _active_workflow_progress()
    render_workflow_stepper(completed_count=done_cnt, active_index=act_idx)

    k1, k2, k3, k4 = st.columns(4)
    with k1:
        render_kpi_card("Active Records", f"{len(df):,}", f"{len(orig_df):,} originally imported")
    with k2:
        rev = analytics.kpis.get("total_revenue")
        if rev is not None:
            render_kpi_card("Total Revenue", format_currency(rev, currency_code), analytics.revenue_source)
        else:
            render_kpi_card("Business Columns", str(len(get_business_columns(df))), "Map columns for sales KPIs")
    with k3:
        render_kpi_card("Missing Cells", f"{missing_total:,}", "Preserved until cleaned")
    with k4:
        render_kpi_card(
            "Exact Duplicates",
            f"{dup_info.exact_duplicate_extra_count:,}",
            f"{dup_info.repeated_order_id_groups} multi-line order(s) safe",
        )

    if insights:
        st.markdown("#### Key Highlights")
        for ins in insights[:4]:
            render_insight_row(ins)

    q1, q2, q3, q4 = st.columns(4)
    with q1:
        if st.button("Manage Files & Mapping", width="stretch"):
            navigate("New Workspace")
    with q2:
        if st.button("Open Data Cleaning", width="stretch"):
            navigate("Data Cleaning")
    with q3:
        if st.button("Explore Analytics", width="stretch"):
            navigate("Analytics")
    with q4:
        if st.button("Export Excel Report", type="primary", width="stretch"):
            navigate("Export Report")

    render_privacy_notice()


# =====================================================================
# PAGE 2: NEW WORKSPACE (Upload, Validate & Intelligent Column Mapping)
# =====================================================================
def render_workspace_page(navigate: Callable[[str], None]) -> None:
    render_topbar(
        "New Workspace — Upload & Mapping",
        "Upload Excel or CSV files, configure sheet options, validate columns, and confirm mappings.",
        _workspace_pills(),
    )

    ws_name = st.text_input(
        "Workspace name",
        value=st.session_state.get("workspace_name", "Untitled Workspace"),
        key="workspace_name_input",
    )
    st.session_state["workspace_name"] = ws_name.strip() or "Untitled Workspace"

    col_up, col_demo = st.columns([2.2, 1.0])
    with col_up:
        uploaded = st.file_uploader(
            f"Upload Excel or CSV files (up to {MAX_FILE_SIZE_MB} MB each)",
            type=["xlsx", "xlsm", "csv"],
            accept_multiple_files=True,
            key="main_file_uploader",
        )
    with col_demo:
        st.markdown("<div style='height:1.65rem;'></div>", unsafe_allow_html=True)
        if st.button("Load Demo Dataset", width="stretch"):
            _load_demo_into_session()
            st.rerun()

    raw_files: dict[str, dict[str, Any]] = st.session_state.get("raw_files", {})
    existing_hashes = {info["hash"]: fname for fname, info in raw_files.items()}
    added_any = False
    dup_messages: list[str] = []

    if uploaded:
        for uf in uploaded:
            if len(raw_files) >= MAX_FILES_PER_WORKSPACE and uf.name not in raw_files:
                dup_messages.append(f"Skipped '{uf.name}': workspace limit of {MAX_FILES_PER_WORKSPACE} files reached.")
                continue
            try:
                content = uf.getvalue()
            except Exception:
                dup_messages.append(f"Could not read '{uf.name}'.")
                continue
            digest = sha256_bytes(content)
            if uf.name in raw_files and raw_files[uf.name]["hash"] == digest:
                continue
            if digest in existing_hashes and existing_hashes[digest] != uf.name:
                dup_messages.append(
                    f"Prevented duplicate upload: '{uf.name}' has identical content to '{existing_hashes[digest]}'."
                )
                continue
            raw_files[uf.name] = {
                "name": uf.name,
                "bytes": content,
                "size": len(content),
                "hash": digest,
                "sheet": None,
                "header_row": None,
                "encoding": None,
                "delimiter": None,
            }
            existing_hashes[digest] = uf.name
            added_any = True

    for msg in dup_messages:
        st.warning(msg)

    if added_any:
        st.session_state["raw_files"] = raw_files
        st.session_state["is_demo"] = False
        with st.spinner("Reading and validating uploaded files..."):
            _rebuild_workspace_data()

    # Optional supporting files (Expenses & Inventory)
    with st.expander("Optional supporting files (Operating Expenses & Inventory)", expanded=False):
        st.caption(
            "Upload separate Expenses and Inventory spreadsheets to unlock Net Profit and Low-Stock Product alerts without mixing them into sales rows."
        )
        ac1, ac2 = st.columns(2)
        with ac1:
            exp_up = st.file_uploader("Operating Expenses (.xlsx / .csv)", type=["xlsx", "csv"], key="exp_uploader")
            if exp_up is not None:
                st.session_state["expenses_file"] = {"name": exp_up.name, "bytes": exp_up.getvalue()}
                st.session_state["expenses_df"] = _load_optional_aux_df(st.session_state["expenses_file"])
            elif st.session_state.get("expenses_file"):
                st.caption(f"Loaded: **{st.session_state['expenses_file']['name']}**")
                if st.button("Remove expenses file", key="rm_exp"):
                    st.session_state["expenses_file"] = None
                    st.session_state["expenses_df"] = None
                    st.rerun()
        with ac2:
            inv_up = st.file_uploader("Inventory Snapshot (.xlsx / .csv)", type=["xlsx", "csv"], key="inv_uploader")
            if inv_up is not None:
                st.session_state["inventory_file"] = {"name": inv_up.name, "bytes": inv_up.getvalue()}
                st.session_state["inventory_df"] = _load_optional_aux_df(st.session_state["inventory_file"])
            elif st.session_state.get("inventory_file"):
                st.caption(f"Loaded: **{st.session_state['inventory_file']['name']}**")
                if st.button("Remove inventory file", key="rm_inv"):
                    st.session_state["inventory_file"] = None
                    st.session_state["inventory_df"] = None
                    st.rerun()

    if not raw_files:
        st.info("Upload one or more `.xlsx`, `.xlsm`, or `.csv` files above, or click **Load Demo Dataset**.")
        return

    # --- Per-file details, worksheet / encoding / header overrides, removal ---
    st.markdown("#### Uploaded Files")
    tables: List[LoadedTable] = st.session_state.get("loaded_tables", [])
    validations = st.session_state.get("validation_results", [])

    # Sync check in case session had files without ingestion
    if not tables:
        _rebuild_workspace_data()
        tables = st.session_state.get("loaded_tables", [])
        validations = st.session_state.get("validation_results", [])

    file_rows = []
    for t, v in zip(tables, validations):
        file_rows.append(
            {
                "File Name": v.source_name,
                "Size": v.file_size_display or format_file_size(t.file_size_bytes),
                "Sheet": v.sheet_name or "CSV",
                "Available Sheets": ", ".join(t.available_sheets) if t.available_sheets else "—",
                "Rows": v.row_count,
                "Columns": v.col_count,
                "Status": v.friendly_status,
                "Details": "; ".join(v.notes + v.info_notes) if (v.notes or v.info_notes) else "Ready to combine.",
            }
        )
    st.dataframe(pd.DataFrame(file_rows), width="stretch", hide_index=True)

    # Per-file advanced settings (worksheet, header row, CSV encoding/delimiter, remove)
    has_cleaning_work = bool(st.session_state.get("cleaning_history"))
    with st.expander("Adjust worksheet, CSV options, or remove individual files", expanded=False):
        changed_file_opts = False
        pending_raw_files: Optional[dict[str, dict[str, Any]]] = None
        for fname in list(raw_files.keys()):
            info = raw_files[fname]
            st.markdown(f"**{fname}** ({format_file_size(info['size'])})")
            fc1, fc2, fc3, fc4 = st.columns([1.4, 1.0, 1.0, 0.7])
            is_csv = fname.lower().endswith(".csv")
            new_sheet_val = info.get("sheet")
            new_hdr_val = info.get("header_row")
            new_enc_val = info.get("encoding")
            new_del_val = info.get("delimiter")
            if not is_csv:
                sheets, _ = get_excel_sheet_names(info["bytes"], fname)
                with fc1:
                    if sheets:
                        cur_sheet = info.get("sheet") if info.get("sheet") in sheets else sheets[0]
                        sel_sheet = st.selectbox(
                            "Worksheet",
                            options=sheets,
                            index=sheets.index(cur_sheet),
                            key=f"ws_{fname}",
                        )
                        # Compare against the displayed default sheet so merely visiting
                        # New Workspace when info["sheet"] is None never triggers a rebuild!
                        if sel_sheet != cur_sheet:
                            new_sheet_val = sel_sheet
                            changed_file_opts = True
                with fc2:
                    hdr_val = int(info.get("header_row") or 0)
                    new_hdr = st.number_input(
                        "Header row (0 = auto)",
                        min_value=0,
                        max_value=50,
                        value=hdr_val,
                        key=f"hdr_{fname}",
                    )
                    new_hdr_opt = int(new_hdr) if new_hdr > 0 else None
                    if new_hdr_opt != info.get("header_row"):
                        new_hdr_val = new_hdr_opt
                        changed_file_opts = True
            else:
                with fc1:
                    enc_opts = ["Auto-detect"] + list(CSV_ENCODINGS)
                    cur_enc = info.get("encoding") or "Auto-detect"
                    sel_enc = st.selectbox("Encoding", enc_opts, index=enc_opts.index(cur_enc), key=f"enc_{fname}")
                    new_enc = None if sel_enc == "Auto-detect" else sel_enc
                    if new_enc != info.get("encoding"):
                        new_enc_val = new_enc
                        changed_file_opts = True
                with fc2:
                    del_map = {"Auto-detect": None, "Comma (,)": ",", "Semicolon (;)": ";", "Tab (\\t)": "\t", "Pipe (|)": "|"}
                    inv_map = {v: k for k, v in del_map.items()}
                    sel_del = st.selectbox(
                        "Delimiter",
                        list(del_map.keys()),
                        index=list(del_map.keys()).index(inv_map.get(info.get("delimiter"), "Auto-detect")),
                        key=f"del_{fname}",
                    )
                    if del_map[sel_del] != info.get("delimiter"):
                        new_del_val = del_map[sel_del]
                        changed_file_opts = True
            if changed_file_opts and pending_raw_files is None:
                pending_raw_files = {k: dict(v) for k, v in raw_files.items()}
            if pending_raw_files is not None and fname in pending_raw_files:
                pending_raw_files[fname].update(
                    {
                        "sheet": new_sheet_val,
                        "header_row": new_hdr_val,
                        "encoding": new_enc_val,
                        "delimiter": new_del_val,
                    }
                )
            with fc4:
                st.markdown("<div style='height:1.65rem;'></div>", unsafe_allow_html=True)
                if st.button("Remove", key=f"rm_{fname}", width="stretch"):
                    updated = {k: dict(v) for k, v in raw_files.items() if k != fname}
                    if has_cleaning_work:
                        st.session_state["pending_rebuild_changes"] = {
                            "raw_files": updated,
                            "reason": f"removing '{fname}'",
                        }
                        st.rerun()
                    st.session_state["raw_files"] = updated
                    _rebuild_workspace_data()
                    st.rerun()
            st.divider()

        if changed_file_opts and pending_raw_files is not None:
            if has_cleaning_work:
                st.session_state["pending_rebuild_changes"] = {
                    "raw_files": pending_raw_files,
                    "reason": "changing worksheet, header row, or CSV parsing options",
                }
            else:
                st.session_state["raw_files"] = pending_raw_files
                _rebuild_workspace_data()
                st.rerun()

    # --- Merge & Column Validation Settings ---
    st.markdown("#### Column Matching & Combine Settings")
    all_cols: list[str] = []
    for t in tables:
        if t.is_valid:
            for c in get_business_columns(t.df):
                if c not in all_cols:
                    all_cols.append(c)

    mc1, mc2 = st.columns([1.2, 1.0])
    with mc1:
        mode_opts = [
            "Same columns as the first file",
            "Choose required columns myself",
            "Allow different columns (keep all files)",
        ]
        pending_restore_mode = st.session_state.pop("pending_restore_schema_mode", None)
        if pending_restore_mode in mode_opts:
            st.session_state["ws_schema_mode_radio"] = pending_restore_mode
        elif "ws_schema_mode_radio" not in st.session_state:
            cur_mode = st.session_state.get("schema_mode", mode_opts[0])
            st.session_state["ws_schema_mode_radio"] = cur_mode if cur_mode in mode_opts else mode_opts[0]
        new_mode = st.radio(
            "How should columns be matched across files?",
            options=mode_opts,
            label_visibility="visible",
            key="ws_schema_mode_radio",
        )
        saved_req = list(st.session_state.get("custom_required_cols", []))
        new_req = saved_req
        if new_mode == "Choose required columns myself":
            new_req = st.multiselect(
                "Required columns",
                options=all_cols,
                default=[c for c in saved_req if c in all_cols] or all_cols,
            )
    with mc2:
        new_auto = st.checkbox(
            "Auto-detect Excel header rows",
            value=st.session_state.get("auto_detect_header", True),
            help="Finds table headers beneath blank or title banner rows without changing cell data.",
        )
        new_strict = st.checkbox(
            "Match exact column spelling & spaces",
            value=st.session_state.get("strict_headers", True),
        )
        new_extra = st.checkbox(
            "Keep extra columns when combining",
            value=st.session_state.get("include_extra_cols", True),
        )
        new_norm = st.checkbox(
            "Fix extra spaces & capitalization in column names",
            value=st.session_state.get("normalize_headers", False),
        )

    req_changed = (new_mode == "Choose required columns myself") and (set(new_req) != set(saved_req))
    settings_changed = (
        new_mode != st.session_state.get("schema_mode")
        or req_changed
        or new_auto != st.session_state.get("auto_detect_header", True)
        or new_strict != st.session_state.get("strict_headers", True)
        or new_extra != st.session_state.get("include_extra_cols", True)
        or new_norm != st.session_state.get("normalize_headers", False)
    )
    if settings_changed:
        if has_cleaning_work:
            st.session_state["pending_rebuild_changes"] = {
                "schema_mode": new_mode,
                "custom_required_cols": new_req,
                "auto_detect_header": new_auto,
                "strict_headers": new_strict,
                "include_extra_cols": new_extra,
                "normalize_headers": new_norm,
                "reason": "changing column-matching or combine settings",
            }
        else:
            st.session_state["schema_mode"] = new_mode
            st.session_state["custom_required_cols"] = new_req
            st.session_state["auto_detect_header"] = new_auto
            st.session_state["strict_headers"] = new_strict
            st.session_state["include_extra_cols"] = new_extra
            st.session_state["normalize_headers"] = new_norm
            _rebuild_workspace_data()
            st.rerun()

    # Confirmation guard so cleaning work is NEVER discarded silently.
    pending_rebuild = st.session_state.get("pending_rebuild_changes")
    if pending_rebuild:
        hist_len = len(st.session_state.get("cleaning_history", []))
        st.warning(
            f"**Confirm reprocessing:** {pending_rebuild.get('reason', 'These changes')} will reload "
            f"the raw files and discard your **{hist_len} cleaning step(s)**."
        )
        pb1, pb2, _ = st.columns([1.35, 1.0, 2.0])
        with pb1:
            if st.button("Apply & Discard Cleaning History", type="primary", width="stretch"):
                for k, v in pending_rebuild.items():
                    if k != "reason":
                        st.session_state[k] = v
                st.session_state.pop("pending_rebuild_changes", None)
                _rebuild_workspace_data()
                st.rerun()
        with pb2:
            if st.button("Keep Current Cleaned Data", width="stretch"):
                st.session_state.pop("pending_rebuild_changes", None)
                st.session_state["pending_restore_schema_mode"] = st.session_state.get("schema_mode")
                st.rerun()

    for note in st.session_state.get("merge_notes", []):
        st.caption(f"• {note}")

    skipped_count = sum(1 for v in validations if v.status == "Error")
    if skipped_count > 0:
        st.warning(
            f"{skipped_count} file(s) were skipped. If they represent different report types, "
            "select **Allow different columns (keep all files)** above."
        )

    # --- Intelligent Column Mapping Confirmation ---
    active_df = st.session_state.get("active_df", pd.DataFrame())
    if active_df.empty:
        return

    st.divider()
    st.markdown("#### Intelligent Column Mapping")
    st.caption(
        "SheetFlow suggests matching roles based on column names. Review, override, or reject any mapping — ambiguous columns are never merged silently. "
        "General spreadsheets work fine with no sales columns mapped."
    )

    biz_cols = get_business_columns(active_df)
    suggestions = suggest_column_mappings(biz_cols)
    cur_mapping = _get_mapping()
    options_list = ["(Not mapped)"] + biz_cols

    groups = ("Core Sales", "Financials & Profit", "Operations & Inventory")
    updated_values = dict(cur_mapping.values)

    for grp in groups:
        with st.expander(f"{grp} mappings", expanded=(grp == "Core Sales")):
            roles = [r for r in MAPPING_ROLES if r.group == grp]
            for role in roles:
                sug = suggestions[role.key]
                r_col1, r_col2, r_col3 = st.columns([1.4, 1.5, 1.3])
                with r_col1:
                    st.markdown(f"**{role.label}**")
                    st.caption(role.description)
                with r_col2:
                    cur_val = updated_values.get(role.key)
                    idx = options_list.index(cur_val) if cur_val in options_list else 0
                    choice = st.selectbox(
                        f"Column for {role.label}",
                        options=options_list,
                        index=idx,
                        key=f"map_role_{role.key}",
                        label_visibility="collapsed",
                    )
                    updated_values[role.key] = None if choice == "(Not mapped)" else choice
                with r_col3:
                    badge = f"Confidence: **{sug.confidence}**"
                    if sug.column and sug.confidence != "None":
                        badge += f" — {sug.reason}"
                    st.caption(badge)
                    if sug.ambiguous_candidates:
                        st.caption(f"Also consider: {', '.join(sug.ambiguous_candidates[:2])}")

    st.session_state["column_mapping"] = ColumnMapping(values=updated_values)
    c_save, c_next, _ = st.columns([1.1, 1.2, 2.0])
    with c_save:
        if st.button("Confirm Column Mapping", type="primary", width="stretch"):
            st.session_state["mapping_confirmed"] = True
            st.success("Column mapping confirmed for Analytics and Export.")
    with c_next:
        if st.button("Continue to Data Preview", width="stretch"):
            st.session_state["mapping_confirmed"] = True
            navigate("Data Preview")


# =====================================================================
# PAGE 3: DATA PREVIEW & PROFILING
# =====================================================================
def render_preview_page(navigate: Callable[[str], None]) -> None:
    if not _has_active_data():
        render_topbar("Data Preview", "Inspect, search, sort, and profile your uploaded records.", [("No Data", "")])
        st.info("No workspace data loaded yet. Upload files in **New Workspace** or load the demo dataset.")
        if st.button("Go to New Workspace", type="primary"):
            navigate("New Workspace")
        return

    active_df: pd.DataFrame = st.session_state["active_df"]
    orig_df: pd.DataFrame = st.session_state["original_df"]
    mapping = _get_mapping()

    render_topbar("Data Preview & Profiling", "Explore records, check completeness, and inspect column statistics.", _workspace_pills())

    view_mode = st.radio(
        "Dataset view",
        options=["Active Dataset (used for analytics & export)", "Original Imported Dataset (unmodified)"],
        horizontal=True,
    )
    source_df = active_df if view_mode.startswith("Active") else orig_df

    miss_summary, _ = inspect_missing_values(source_df)
    total_missing = int(miss_summary["Missing Count"].sum()) if not miss_summary.empty else 0
    dup_info = inspect_duplicates(source_df, order_id_col=mapping.order_id)
    raw_files_count = len(st.session_state.get("raw_files", {}))
    quality_issues = total_missing + dup_info.exact_duplicate_extra_count

    m1, m2, m3, m4, m5, m6 = st.columns(6)
    with m1:
        render_kpi_card("Total Records", f"{len(source_df):,}")
    with m2:
        render_kpi_card("Columns", f"{len(get_business_columns(source_df))}")
    with m3:
        render_kpi_card("Uploaded Files", f"{raw_files_count}")
    with m4:
        render_kpi_card("Missing Cells", f"{total_missing:,}")
    with m5:
        render_kpi_card("Exact Duplicates", f"{dup_info.exact_duplicate_extra_count:,}")
    with m6:
        render_kpi_card("Quality Items", f"{quality_issues:,}")

    # Search, column picker, sort, source column visibility
    biz_cols = get_business_columns(source_df)
    c1, c2, c3, c4 = st.columns([2.0, 1.5, 1.2, 0.8])
    with c1:
        query = st.text_input("Search across columns", placeholder="Order ID, customer, product...")
    with c2:
        selected_cols = st.multiselect("Visible columns", options=biz_cols, default=biz_cols)
    with c3:
        sort_col = st.selectbox("Sort by", options=["(Original order)"] + biz_cols)
    with c4:
        sort_asc = st.checkbox("Ascending", value=True, disabled=(sort_col == "(Original order)"))

    show_source = st.checkbox("Show source file & worksheet columns", value=True)
    display_cols = list(selected_cols or biz_cols)
    if show_source:
        for meta_c in (META_SOURCE_FILE, META_SOURCE_SHEET):
            if meta_c in source_df.columns:
                display_cols.append(meta_c)

    view_df = source_df[display_cols].copy()
    view_df = view_df.rename(columns={META_SOURCE_FILE: "Source File", META_SOURCE_SHEET: "Source Sheet"})

    if query.strip():
        needle = query.strip().lower()
        mask = view_df.astype(str).apply(
            lambda col: col.str.lower().str.contains(needle, na=False, regex=False)
        ).any(axis=1)
        view_df = view_df.loc[mask]

    if sort_col != "(Original order)" and sort_col in view_df.columns:
        try:
            view_df = view_df.sort_values(by=sort_col, ascending=sort_asc, na_position="last")
        except TypeError:
            view_df = view_df.sort_values(
                by=sort_col, ascending=sort_asc, key=lambda s: s.astype(str), na_position="last"
            )

    # Safe pagination
    total_matching = len(view_df)
    page_size = st.selectbox(
        "Rows per page",
        options=[25, DEFAULT_PREVIEW_PAGE_SIZE, 100, 250, min(500, MAX_PREVIEW_ROWS_HARD_LIMIT)],
        index=1,
    )
    total_pages = max(1, (total_matching + page_size - 1) // page_size)
    p1, p2 = st.columns([1.0, 3.0])
    with p1:
        page_num = int(st.number_input("Page", min_value=1, max_value=total_pages, value=1, step=1))
    start_idx = (page_num - 1) * page_size
    end_idx = min(start_idx + page_size, total_matching)
    with p2:
        st.markdown("<div style='height:1.9rem;'></div>", unsafe_allow_html=True)
        st.caption(
            f"Showing rows **{start_idx + 1 if total_matching else 0:,}–{end_idx:,}** of **{total_matching:,}** matching record(s) "
            f"(capped at {MAX_PREVIEW_ROWS_HARD_LIMIT} rows/page for browser responsiveness)."
        )

    page_slice = view_df.iloc[start_idx:end_idx]
    st.dataframe(prepare_df_for_display(page_slice), width="stretch", hide_index=True)

    with st.expander("Column Profiling & Numeric Summaries", expanded=False):
        st.dataframe(build_column_profile(source_df), width="stretch", hide_index=True)


# =====================================================================
# PAGE 4: DATA CLEANING WORKBENCH
# =====================================================================
def render_cleaning_page(navigate: Callable[[str], None]) -> None:
    if not _has_active_data():
        render_topbar("Data Cleaning", "Preview, confirm, apply, and undo transformations safely.", [("No Data", "")])
        st.info("Upload files in **New Workspace** or load the demo dataset first.")
        return

    active_df: pd.DataFrame = st.session_state["active_df"]
    orig_df: pd.DataFrame = st.session_state["original_df"]
    history: List[CleaningStep] = st.session_state.get("cleaning_history", [])
    undo_stack: list = st.session_state.get("undo_stack", [])
    mapping = _get_mapping()
    biz_cols = get_business_columns(active_df)

    render_topbar("Data Cleaning Workbench", "Every transformation is opt-in, previewed before applying, and fully reversible.", _workspace_pills())

    # Before / After bar + Undo & Reset
    orig_miss = int(inspect_missing_values(orig_df)[0]["Missing Count"].sum()) if not orig_df.empty else 0
    curr_miss = int(inspect_missing_values(active_df)[0]["Missing Count"].sum()) if not active_df.empty else 0
    b1, b2, b3, b4, b5 = st.columns([1.0, 1.0, 1.0, 0.9, 1.0])
    with b1:
        render_kpi_card("Rows (Before → Now)", f"{len(orig_df):,} → {len(active_df):,}")
    with b2:
        render_kpi_card("Missing Cells", f"{orig_miss:,} → {curr_miss:,}")
    with b3:
        render_kpi_card("Steps Applied", f"{len(history)}")
    with b4:
        st.markdown("<div style='height:1.1rem;'></div>", unsafe_allow_html=True)
        if st.button("Undo Last Step", disabled=not undo_stack, width="stretch"):
            restored = undo_stack.pop()
            if history:
                history.pop()
            st.session_state["active_df"] = restored
            st.session_state["undo_stack"] = undo_stack
            st.session_state["cleaning_history"] = history
            st.session_state["duplicates_removed_flag"] = any(
                s.operation == "Remove Duplicates" and s.affected_rows > 0 for s in history
            )
            st.success("Reverted the most recent cleaning step.")
            st.rerun()
    with b5:
        st.markdown("<div style='height:1.1rem;'></div>", unsafe_allow_html=True)
        if st.button("Reset to Original", disabled=not history, width="stretch"):
            st.session_state["active_df"] = orig_df.copy()
            st.session_state["undo_stack"] = []
            st.session_state["cleaning_history"] = []
            st.session_state["duplicates_removed_flag"] = False
            st.success("Dataset reset to the original imported rows.")
            st.rerun()

    tab_dup, tab_miss, tab_text, tab_col, tab_filter, tab_invalid = st.tabs(
        ["Duplicates", "Missing Values", "Text & Format", "Columns & Types", "Filter Rows", "Invalid Values"]
    )

    # --- 1. Duplicates ---
    with tab_dup:
        st.markdown("Detect exact duplicate rows (ignoring source-file metadata) or check selected key columns.")
        st.caption(
            "Note: Repeated Order IDs are **not** automatically treated as duplicates because one order can contain multiple line items."
        )
        dup_keys = st.multiselect(
            "Key columns (leave empty to check all business columns)",
            options=biz_cols,
            default=[],
            key="cl_dup_keys",
        )
        if dup_keys and mapping.order_id and dup_keys == [mapping.order_id]:
            st.warning(
                f"You selected only '{mapping.order_id}'. If orders have multiple line items, removing duplicates on Order ID alone will delete legitimate items."
            )
        dup_analysis = inspect_duplicates(active_df, subset=dup_keys or None, order_id_col=mapping.order_id)

        d1, d2 = st.columns(2)
        with d1:
            render_kpi_card("Extra Duplicate Rows", f"{dup_analysis.exact_duplicate_extra_count:,}", "Matches on selected columns")
        with d2:
            render_kpi_card(
                "Multi-Line Orders",
                f"{dup_analysis.repeated_order_id_groups:,}",
                f"{dup_analysis.repeated_order_id_count:,} row(s) share Order ID but differ",
            )

        if not dup_analysis.exact_duplicate_rows.empty:
            with st.expander(f"Preview duplicate rows ({len(dup_analysis.exact_duplicate_rows):,} row(s) involved)", expanded=True):
                prev_cols = get_business_columns(dup_analysis.exact_duplicate_rows)
                st.dataframe(prepare_df_for_display(dup_analysis.exact_duplicate_rows[prev_cols].head(50)), width="stretch", hide_index=True)

            keep_choice = st.selectbox("Which copy to keep", ["first", "last"], key="cl_dup_keep")
            confirm_dup = st.checkbox(
                f"Confirm deleting {dup_analysis.exact_duplicate_extra_count:,} duplicate row(s)",
                key="cl_dup_confirm",
            )
            if st.button("Remove Duplicate Rows", type="primary", disabled=not confirm_dup):
                new_df, _, step = remove_duplicates_step(
                    active_df, subset=dup_keys or None, keep=keep_choice, step_number=len(history) + 1
                )
                _push_cleaning_snapshot(active_df, new_df, step)
                st.success(step.description)
                st.rerun()
        else:
            st.success("No duplicate rows found with the selected columns.")

    # --- 2. Missing Values ---
    with tab_miss:
        miss_sum, miss_rows = inspect_missing_values(active_df)
        st.dataframe(miss_sum, width="stretch", hide_index=True)

        if not miss_rows.empty:
            with st.expander(f"Preview rows containing missing values ({len(miss_rows):,} row(s))"):
                st.dataframe(prepare_df_for_display(miss_rows[biz_cols].head(50)), width="stretch", hide_index=True)

        st.markdown("##### Apply Optional Missing-Value Action")
        m_strat_label = st.selectbox(
            "Action",
            options=[
                "Fill blank text cells with a custom label",
                "Fill missing numeric cells with median",
                "Fill missing numeric cells with mean",
                "Fill missing numeric cells with custom number",
                "Fill missing numeric cells with 0 (explicit approval required)",
                "Drop rows containing missing values",
            ],
            key="cl_miss_strat",
        )
        strat_map = {
            "Fill blank text cells with a custom label": "fill_text",
            "Fill missing numeric cells with median": "fill_median",
            "Fill missing numeric cells with mean": "fill_mean",
            "Fill missing numeric cells with custom number": "fill_custom_numeric",
            "Fill missing numeric cells with 0 (explicit approval required)": "fill_zero",
            "Drop rows containing missing values": "drop_rows",
        }
        strat = strat_map[m_strat_label]
        m_cols = st.multiselect("Target columns (empty = all)", options=biz_cols, key="cl_miss_cols")
        fill_val: Any = None
        if strat == "fill_text":
            fill_val = st.text_input("Replacement text", value="Not Provided", key="cl_miss_text")
        elif strat == "fill_custom_numeric":
            fill_val = st.number_input("Replacement number", value=0.0, key="cl_miss_num")

        _, preview_step = handle_missing_values_step(
            active_df, strategy=strat, columns=m_cols or None, fill_value=fill_val, dry_run=True
        )
        st.info(f"Impact preview: {preview_step.description}")

        needs_confirm = strat in ("drop_rows", "fill_zero")
        confirmed = True
        if needs_confirm:
            msg = (
                f"Confirm dropping {preview_step.affected_rows:,} row(s)."
                if strat == "drop_rows"
                else "Confirm replacing missing financial/numeric values with 0."
            )
            confirmed = st.checkbox(msg, key=f"cl_miss_conf_{strat}")

        if st.button("Apply Missing-Value Action", type="primary", disabled=(not confirmed or preview_step.affected_rows == 0)):
            new_df, step = handle_missing_values_step(
                active_df, strategy=strat, columns=m_cols or None, fill_value=fill_val, step_number=len(history) + 1
            )
            _push_cleaning_snapshot(active_df, new_df, step)
            st.success(step.description)
            st.rerun()

    # --- 3. Text & Format ---
    with tab_text:
        dim_cols = [
            c
            for c in [mapping.product, mapping.category, mapping.customer, mapping.branch, mapping.payment_method]
            if c and c in biz_cols
        ]
        variant_df = detect_category_variants(active_df, dim_cols or biz_cols)
        if not variant_df.empty:
            st.warning(
                f"Detected **{len(variant_df)}** likely category/label variant group(s) caused by spacing or capitalization differences."
            )
            st.dataframe(variant_df, width="stretch", hide_index=True)
            variant_cols = sorted(variant_df["Column"].unique().tolist())
            if st.button("Standardize Detected Variants (Trim & Title Case)", type="primary", key="cl_std_variants"):
                trimmed_df, s_trim = trim_whitespace_step(
                    active_df, variant_cols, collapse_spaces=True, step_number=len(history) + 1
                )
                final_df, s_case = normalize_case_step(
                    trimmed_df, variant_cols, mode="title", step_number=len(history) + 2
                )
                if s_trim.affected_rows > 0:
                    _push_cleaning_snapshot(active_df, trimmed_df, s_trim)
                if s_case.affected_rows > 0:
                    _push_cleaning_snapshot(trimmed_df, final_df, s_case)
                st.success(
                    f"Standardized [{', '.join(variant_cols)}] ({s_trim.affected_rows} trimmed, {s_case.affected_rows} re-cased)."
                )
                st.rerun()
            st.divider()

        t_col1, t_col2 = st.columns(2)
        with t_col1:
            st.markdown("##### Trim Whitespace")
            ws_cols = st.multiselect("Columns (empty = all text columns)", options=biz_cols, key="cl_ws_cols")
            collapse = st.checkbox("Collapse multiple internal spaces", value=True, key="cl_ws_collapse")
            _, prev_ws = trim_whitespace_step(active_df, ws_cols or None, collapse_spaces=collapse, dry_run=True)
            st.caption(f"Preview: **{prev_ws.affected_rows:,}** cell(s) will be trimmed.")
            if st.button("Trim Whitespace", disabled=prev_ws.affected_rows == 0):
                new_df, step = trim_whitespace_step(active_df, ws_cols or None, collapse_spaces=collapse, step_number=len(history) + 1)
                _push_cleaning_snapshot(active_df, new_df, step)
                st.success(step.description)
                st.rerun()

        with t_col2:
            st.markdown("##### Case Normalization")
            case_cols = st.multiselect("Columns to normalize", options=biz_cols, key="cl_case_cols")
            case_mode = st.selectbox("Case style", ["title", "upper", "lower"], key="cl_case_mode")
            if case_cols:
                _, prev_case = normalize_case_step(active_df, case_cols, mode=case_mode, dry_run=True)
                st.caption(f"Preview: **{prev_case.affected_rows:,}** cell(s) will change.")
                if st.button("Normalize Case", disabled=prev_case.affected_rows == 0):
                    new_df, step = normalize_case_step(active_df, case_cols, mode=case_mode, step_number=len(history) + 1)
                    _push_cleaning_snapshot(active_df, new_df, step)
                    st.success(step.description)
                    st.rerun()

        st.divider()
        st.markdown("##### Numeric Format Standardization")
        num_cols = st.multiselect("Numeric / currency columns to clean & round", options=biz_cols, key="cl_num_cols")
        decs = st.number_input("Decimal places", min_value=0, max_value=6, value=2, key="cl_num_decs")
        if num_cols and st.button("Standardize Selected Numbers"):
            new_df, step = standardize_numeric_step(active_df, num_cols, decimals=int(decs), step_number=len(history) + 1)
            _push_cleaning_snapshot(active_df, new_df, step)
            st.success(step.description)
            st.rerun()

    # --- 4. Columns & Types ---
    with tab_col:
        c1, c2 = st.columns(2)
        with c1:
            st.markdown("##### Rename Column")
            old_c = st.selectbox("Select column", options=biz_cols, key="cl_ren_old")
            new_c = st.text_input("New column name", value=old_c, key="cl_ren_new")
            if st.button("Rename Column"):
                try:
                    new_df, step = rename_column_step(active_df, old_c, new_c, step_number=len(history) + 1)
                    _push_cleaning_snapshot(active_df, new_df, step)
                    st.success(step.description)
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))

        with c2:
            st.markdown("##### Convert Data Type / Standardize Date")
            conv_col = st.selectbox("Column to convert", options=biz_cols, key="cl_conv_col")
            target_t = st.selectbox("Target type", ["date", "numeric", "integer", "text"], key="cl_conv_type")
            date_fmt = "%Y-%m-%d"
            if target_t == "date":
                date_fmt = st.selectbox("Date format", ["%Y-%m-%d", "%d-%m-%Y", "%m/%d/%Y"], key="cl_date_fmt")
            if st.button("Convert Column"):
                try:
                    new_df, step = convert_column_type_step(
                        active_df, conv_col, target_t, date_format=date_fmt, step_number=len(history) + 1
                    )
                    _push_cleaning_snapshot(active_df, new_df, step)
                    st.success(step.description)
                    st.rerun()
                except ValueError as exc:
                    st.error(str(exc))

        st.divider()
        st.markdown("##### Remove Columns")
        drop_cols = st.multiselect("Columns to remove", options=biz_cols, key="cl_drop_cols")
        confirm_drop = st.checkbox("Confirm permanent column removal from active dataset", disabled=not drop_cols, key="cl_drop_conf")
        if drop_cols and st.button("Remove Selected Columns", disabled=not confirm_drop):
            try:
                new_df, step = remove_columns_step(active_df, drop_cols, step_number=len(history) + 1)
                _push_cleaning_snapshot(active_df, new_df, step)
                st.success(step.description)
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))

    # --- 5. Filter Rows ---
    with tab_filter:
        st.markdown("Keep or remove rows matching a condition.")
        f1, f2, f3, f4 = st.columns([1.4, 1.1, 1.2, 0.9])
        with f1:
            f_col = st.selectbox("Column", options=biz_cols, key="cl_filt_col")
        with f2:
            f_op = st.selectbox("Condition", ["equals", "not_equals", "contains", "greater_than", "less_than", "not_empty"], key="cl_filt_op")
        with f3:
            f_val = st.text_input("Value", disabled=(f_op == "not_empty"), key="cl_filt_val")
        with f4:
            f_act = st.selectbox("Action", ["keep", "remove"], key="cl_filt_act")

        try:
            _, prev_flt = filter_rows_step(active_df, f_col, f_op, f_val, f_act, dry_run=True)
            st.info(f"Impact preview: **{prev_flt.affected_rows:,}** row(s) would be removed.")
            conf_flt = st.checkbox(f"Confirm removing {prev_flt.affected_rows:,} row(s)", key="cl_filt_conf")
            if st.button("Apply Row Filter", type="primary", disabled=(not conf_flt or prev_flt.affected_rows == 0)):
                new_df, step = filter_rows_step(active_df, f_col, f_op, f_val, f_act, step_number=len(history) + 1)
                _push_cleaning_snapshot(active_df, new_df, step)
                st.success(step.description)
                st.rerun()
        except Exception as exc:
            st.warning(f"Adjust filter value: {exc}")

    # --- 6. Invalid Values (Read-Only Inspection) ---
    with tab_invalid:
        st.caption("Read-only scan for invalid dates, non-numeric financial strings, and negative/refund values.")
        date_guess = [c for c in [mapping.date] if c]
        num_guess = [c for c in [mapping.revenue, mapping.quantity, mapping.unit_price, mapping.unit_cost, mapping.discount, mapping.amount_paid] if c]
        date_check = st.multiselect("Date columns to inspect", options=biz_cols, default=date_guess, key="cl_inv_dates")
        num_check = st.multiselect("Numeric/financial columns to inspect", options=biz_cols, default=num_guess, key="cl_inv_nums")
        issues_df = identify_invalid_values(active_df, date_check, num_check)
        if issues_df.empty:
            st.success("No invalid dates, non-numeric values, or negative amounts detected in selected columns.")
        else:
            st.dataframe(issues_df, width="stretch", hide_index=True)

    # --- Cleaning History ---
    st.divider()
    st.markdown("#### Transformation History")
    if not history:
        st.caption("No cleaning transformations applied yet — original imported data is preserved.")
    else:
        hist_df = pd.DataFrame(
            [
                {
                    "Step": s.step_number,
                    "Time": s.timestamp,
                    "Operation": s.operation,
                    "Affected": s.affected_rows,
                    "Rows": f"{s.before_rows:,} → {s.after_rows:,}",
                    "Details": s.description,
                }
                for s in history
            ]
        )
        st.dataframe(hist_df, width="stretch", hide_index=True)


# =====================================================================
# PAGE 5: ANALYTICS DASHBOARD & BUSINESS INSIGHTS
# =====================================================================
def _render_filter_bar(df: pd.DataFrame, mapping: ColumnMapping) -> DashboardFilters:
    filters = DashboardFilters()
    with st.expander("Filters", expanded=False):
        c1, c2, c3 = st.columns(3)
        if mapping.date and mapping.date in df.columns:
            parsed = parse_dates_safe(df[mapping.date]).dropna()
            if not parsed.empty:
                min_d, max_d = parsed.min().date(), parsed.max().date()
                with c1:
                    chosen_range = st.date_input(
                        "Date range",
                        value=(min_d, max_d),
                        min_value=min_d,
                        max_value=max_d,
                        key="an_date_range",
                    )
                    if isinstance(chosen_range, (list, tuple)) and len(chosen_range) == 2:
                        if chosen_range[0] != min_d or chosen_range[1] != max_d:
                            filters.date_start = pd.Timestamp(chosen_range[0])
                            filters.date_end = pd.Timestamp(chosen_range[1])

        def _opts(col: Optional[str]) -> list[str]:
            if not col or col not in df.columns:
                return []
            return sorted(df[col].dropna().astype(str).unique().tolist())

        with c2:
            p_opts = _opts(mapping.product)
            if p_opts:
                filters.products = st.multiselect("Product", p_opts, key="an_prod")
            cat_opts = _opts(mapping.category)
            if cat_opts:
                filters.categories = st.multiselect("Category", cat_opts, key="an_cat")
        with c3:
            cust_opts = _opts(mapping.customer)
            if cust_opts:
                filters.customers = st.multiselect("Customer", cust_opts, key="an_cust")
            br_opts = _opts(mapping.branch)
            if br_opts:
                filters.branches = st.multiselect("Branch / Region", br_opts, key="an_branch")

        c4, c5 = st.columns(2)
        with c4:
            pm_opts = _opts(mapping.payment_method)
            if pm_opts:
                filters.payment_methods = st.multiselect("Payment method", pm_opts, key="an_pm")
        with c5:
            src_opts = _opts(META_SOURCE_FILE)
            if len(src_opts) > 1:
                filters.source_files = st.multiselect("Source file", src_opts, key="an_src")
    return filters


def render_analytics_page(navigate: Callable[[str], None]) -> None:
    if not _has_active_data():
        render_topbar("Analytics Dashboard", "Interactive KPIs, trends, profitability, and business insights.", [("No Data", "")])
        st.info("Upload files in **New Workspace** or try the **Demo Dataset** to unlock analytics.")
        return

    df: pd.DataFrame = st.session_state["active_df"]
    mapping = _get_mapping()
    currency_code = st.session_state.get("currency_code", DEFAULT_CURRENCY_CODE)
    symbol = get_currency(currency_code).symbol
    low_stock_thr = int(st.session_state.get("low_stock_threshold", DEFAULT_LOW_STOCK_THRESHOLD))

    filters = _render_filter_bar(df, mapping)
    st.session_state["active_filters"] = filters

    period_freq = st.radio("Trend grouping", ["Monthly", "Weekly", "Daily"], horizontal=True, key="an_freq")

    analytics = compute_analytics(
        df,
        mapping,
        period_freq=period_freq,
        filters=filters,
        expenses_df=st.session_state.get("expenses_df"),
        inventory_df=st.session_state.get("inventory_df"),
        low_stock_threshold=low_stock_thr,
    )
    filtered_df = apply_dashboard_filters(df, mapping, filters)
    dup_info = inspect_duplicates(filtered_df, order_id_col=mapping.order_id)
    miss_total = int(inspect_missing_values(filtered_df)[0]["Missing Count"].sum()) if not filtered_df.empty else 0
    insights = generate_insights(analytics, dup_info, currency_code, miss_total, low_stock_thr)

    pills = _workspace_pills()
    if analytics.is_filtered:
        pills.append((f"Filtered: {analytics.filtered_row_count:,} of {analytics.total_row_count:,}", "info"))
    else:
        pills.append(("Full Active Dataset", ""))
    render_topbar(
        "Analytics Dashboard",
        "Business metrics calculated strictly from your active dataset and confirmed mappings.",
        pills,
    )

    for w in analytics.warnings:
        st.warning(w)

    dim_check_cols = [
        c
        for c in [mapping.product, mapping.category, mapping.customer, mapping.branch, mapping.payment_method]
        if c and c in df.columns
    ]
    cat_variants = detect_category_variants(df, dim_check_cols) if dim_check_cols else pd.DataFrame()
    if not cat_variants.empty:
        affected_cols = ", ".join(sorted(cat_variants["Column"].unique().tolist()))
        st.warning(
            f"Detected **{len(cat_variants)}** capitalization/whitespace variant group(s) in [{affected_cols}]. "
            "Original values are preserved — standardize them optionally in **Data Cleaning → Text & Format**."
        )

    if analytics.filtered_row_count == 0:
        st.warning("No records match the current filters. Adjust or clear filters above.")
        return

    if analytics.revenue_source == "Unavailable":
        st.info(
            "No revenue/sales column is currently mapped. Visit **New Workspace → Intelligent Column Mapping** to map your columns, or use **Data Preview** for general spreadsheets."
        )
        if st.button("Open Column Mapping"):
            navigate("New Workspace")
        return

    # --- KPI Grid (only real computed values; unavailable clearly labeled) ---
    kpis = analytics.kpis
    st.markdown("#### Key Performance Indicators")
    r1 = st.columns(4)
    with r1[0]:
        render_kpi_card("Total Revenue", format_currency(kpis["total_revenue"], currency_code), analytics.revenue_source)
    with r1[1]:
        render_kpi_card("Total Orders", f"{kpis['total_orders']:,}", f"Date range: {kpis['date_start']} to {kpis['date_end']}" if kpis["date_start"] != "—" else "")
    with r1[2]:
        render_kpi_card(
            "Quantity Sold",
            f"{kpis['total_units']:,.0f}" if kpis["total_units"] is not None else "Unavailable",
            "Units across orders" if kpis["total_units"] is not None else "Map Quantity column",
            unavailable=(kpis["total_units"] is None),
        )
    with r1[3]:
        render_kpi_card(
            "Average Order Value",
            format_currency(kpis["avg_order_value"], currency_code) if kpis["avg_order_value"] is not None else "Unavailable",
            "Revenue per unique order",
            unavailable=(kpis["avg_order_value"] is None),
        )

    r2 = st.columns(4)
    with r2[0]:
        render_kpi_card(
            "Unique Customers",
            f"{kpis['unique_customers']:,}" if kpis["unique_customers"] is not None else "Unavailable",
            "" if kpis["unique_customers"] is not None else "Map Customer column",
            unavailable=(kpis["unique_customers"] is None),
        )
    with r2[1]:
        render_kpi_card(
            "Best-Selling Product",
            str(kpis["best_selling_product"]) if kpis["best_selling_product"] else "Unavailable",
            format_currency(kpis["best_selling_product_revenue"], currency_code) if kpis["best_selling_product_revenue"] is not None else "Map Product column",
            unavailable=(not kpis["best_selling_product"]),
        )
    with r2[2]:
        render_kpi_card(
            "Gross Profit",
            format_currency(kpis["gross_profit"], currency_code) if kpis["gross_profit"] is not None else "Unavailable",
            f"Margin: {format_percent(kpis['gross_margin_pct'])}" if kpis["gross_profit"] is not None else "Requires cost column",
            unavailable=(kpis["gross_profit"] is None),
        )
    with r2[3]:
        if kpis["net_profit"] is not None:
            net_note = f"After {format_currency(kpis['total_expenses'], currency_code)} expenses"
        elif kpis.get("expenses_scope") == "workspace_wide" and analytics.is_filtered:
            net_note = "Filtered view — workspace expenses not deducted"
        else:
            net_note = "Requires cost + expenses"
        render_kpi_card(
            "Net Profit",
            format_currency(kpis["net_profit"], currency_code) if kpis["net_profit"] is not None else "Unavailable",
            net_note,
            unavailable=(kpis["net_profit"] is None),
        )

    r3 = st.columns(4)
    with r3[0]:
        render_kpi_card(
            "Outstanding Payments",
            format_currency(kpis["outstanding_payments"], currency_code) if kpis["outstanding_payments"] is not None else "Unavailable",
            f"{kpis['unpaid_order_count']:,} open transaction(s)" if kpis["unpaid_order_count"] is not None else "Map Amount Paid / Status",
            unavailable=(kpis["outstanding_payments"] is None),
        )
    with r3[1]:
        inv_note = (
            f"≤ {low_stock_thr} units" + (" (workspace-wide)" if kpis.get("inventory_scope") == "workspace_wide" and analytics.is_filtered else " on hand")
            if kpis["low_stock_count"] is not None
            else "Upload inventory file"
        )
        render_kpi_card(
            "Low-Stock Products",
            f"{kpis['low_stock_count']:,}" if kpis["low_stock_count"] is not None else "Unavailable",
            inv_note,
            unavailable=(kpis["low_stock_count"] is None),
        )
    with r3[2]:
        pc = analytics.period_comparison
        if pc and pc.change_pct is not None:
            if pc.is_partial_period and pc.matched_change_pct is not None and pc.matched_days is not None:
                sign = "+" if pc.matched_change_pct > 0 else ""
                render_kpi_card(
                    "Period Change (Partial)",
                    f"{sign}{pc.matched_change_pct:.1f}%",
                    f"Days 1–{pc.matched_days}: {pc.current_period_label} vs {pc.previous_period_label}",
                )
            elif pc.is_partial_period:
                sign = "+" if pc.change_pct > 0 else ""
                render_kpi_card(
                    "Period Change (Partial)",
                    f"{sign}{pc.change_pct:.1f}%",
                    pc.comparison_note or f"{pc.current_period_label} vs {pc.previous_period_label}",
                )
            else:
                sign = "+" if pc.change_pct > 0 else ""
                render_kpi_card(
                    "Period Change",
                    f"{sign}{pc.change_pct:.1f}%",
                    f"{pc.current_period_label} vs {pc.previous_period_label}",
                )
        else:
            render_kpi_card("Period Change", "Unavailable", "Needs ≥ 2 periods", unavailable=True)
    with r3[3]:
        render_kpi_card("Gross Margin %", format_percent(kpis["gross_margin_pct"]), "Revenue − Cost / Revenue" if kpis["gross_margin_pct"] is not None else "Requires cost data", unavailable=(kpis["gross_margin_pct"] is None))

    # --- Charts (dark-mode aware vibrant palette!) ---
    dark_mode = bool(st.session_state.get("dark_mode", False))
    c_emerald = "#34D399" if dark_mode else "#059669"
    c_blue = "#60A5FA" if dark_mode else "#1D4ED8"
    c_neutral = "#CBD5E1" if dark_mode else "#334155"
    c_point = "#F8FAFC" if dark_mode else "#0F172A"
    c_qty = "#94A3B8" if dark_mode else "#475569"

    if not analytics.by_period.empty:
        st.markdown(f"#### Revenue Trend ({period_freq})")
        line = (
            alt.Chart(analytics.by_period)
            .mark_line(color=c_emerald, strokeWidth=2.5, point=alt.OverlayMarkDef(color=c_point, size=60))
            .encode(
                x=alt.X("Period:N", sort=None, title="Period"),
                y=alt.Y("Total Revenue:Q", title=f"Revenue ({symbol})"),
                tooltip=[
                    alt.Tooltip("Period:N"),
                    alt.Tooltip("Total Revenue:Q", format=",.2f", title=f"Revenue ({symbol})"),
                    alt.Tooltip("Orders:Q", format=","),
                ],
            )
            .properties(height=280)
        )
        st.altair_chart(_apply_chart_theme(line, dark_mode), width="stretch")

    c_left, c_right = st.columns(2)
    with c_left:
        if not analytics.by_product.empty:
            st.markdown("#### Revenue by Product")
            st.altair_chart(
                _make_currency_bar_chart(analytics.by_product, "Product", "Total Revenue", symbol, True, c_emerald, dark_mode=dark_mode),
                width="stretch",
            )
    with c_right:
        if not analytics.by_category.empty:
            st.markdown("#### Revenue by Category")
            st.altair_chart(
                _make_currency_bar_chart(analytics.by_category, "Category", "Total Revenue", symbol, True, c_blue, dark_mode=dark_mode),
                width="stretch",
            )

    c_l2, c_r2 = st.columns(2)
    with c_l2:
        if not analytics.by_customer.empty:
            st.markdown("#### Top Customers")
            st.altair_chart(
                _make_currency_bar_chart(analytics.by_customer, "Customer", "Total Revenue", symbol, True, c_neutral, dark_mode=dark_mode),
                width="stretch",
            )
    with c_r2:
        if not analytics.by_payment_method.empty:
            st.markdown("#### Payment Method Distribution")
            st.altair_chart(
                _make_currency_bar_chart(analytics.by_payment_method, "Payment Method", "Total Revenue", symbol, False, c_emerald, dark_mode=dark_mode),
                width="stretch",
            )

    c_l3, c_r3 = st.columns(2)
    with c_l3:
        if not analytics.by_branch_or_source.empty:
            st.markdown("#### Revenue by Branch / Source File")
            st.altair_chart(
                _make_currency_bar_chart(analytics.by_branch_or_source, "Branch / Source", "Total Revenue", symbol, False, c_blue, dark_mode=dark_mode),
                width="stretch",
            )
    with c_r3:
        if not analytics.by_product.empty and "Units Sold" in analytics.by_product.columns:
            st.markdown("#### Quantity Sold by Product")
            q_chart = (
                alt.Chart(analytics.by_product.head(10))
                .mark_bar(color=c_qty, cornerRadiusEnd=4)
                .encode(
                    x=alt.X("Units Sold:Q", title="Units Sold"),
                    y=alt.Y("Product:N", sort="-x", title=None),
                    tooltip=[alt.Tooltip("Product:N"), alt.Tooltip("Units Sold:Q", format=",")],
                )
                .properties(height=270)
            )
            st.altair_chart(_apply_chart_theme(q_chart, dark_mode), width="stretch")

    if not analytics.profitability_by_product.empty:
        st.markdown("#### Profitability Analysis by Product")
        st.dataframe(analytics.profitability_by_product, width="stretch", hide_index=True)

    if not analytics.low_stock_df.empty:
        st.markdown(f"#### Low-Stock Products (≤ {low_stock_thr} units)")
        st.dataframe(prepare_df_for_display(analytics.low_stock_df), width="stretch", hide_index=True)

    # --- Actionable Business Insights ---
    st.divider()
    st.markdown("#### Actionable Business Insights")
    st.caption("Generated deterministically from your calculated metrics (no external AI APIs).")
    if not insights:
        st.info("No notable insights generated for the current selection.")
    else:
        for ins in insights:
            render_insight_row(ins)


# =====================================================================
# PAGE 6: EXPORT REPORT CENTER
# =====================================================================
def render_export_page(navigate: Callable[[str], None]) -> None:
    if not _has_active_data():
        render_topbar("Export Report", "Generate client-ready Excel reports and clean datasets.", [("No Data", "")])
        st.info("Upload files in **New Workspace** or load the **Demo Dataset** before exporting.")
        return

    active_df: pd.DataFrame = st.session_state["active_df"]
    orig_df: pd.DataFrame = st.session_state["original_df"]
    mapping = _get_mapping()
    history: List[CleaningStep] = st.session_state.get("cleaning_history", [])
    validations = st.session_state.get("validation_results", [])
    filters: DashboardFilters = st.session_state.get("active_filters", DashboardFilters())

    render_topbar("Export Report Center", "Customize worksheets, currency formatting, and export validated business deliverables.", _workspace_pills())

    e1, e2 = st.columns([1.2, 1.0])
    with e1:
        report_type = st.selectbox(
            "Export package",
            options=[
                "Professional Excel Report (.xlsx)",
                "Full Report with Audit Logs (.xlsx)",
                "Data Quality Report (.xlsx)",
                "Cleaned Dataset (.xlsx)",
                "Cleaned Dataset (.csv)",
            ],
            key="ex_type",
        )
        business_name = st.text_input("Business name (optional)", value=st.session_state.get("business_name", ""), key="ex_biz")
        report_title = st.text_input("Report title", value=f"{business_name + ' — ' if business_name else ''}Business Sales & Data Quality Report", key="ex_title")
    with e2:
        cur_codes = list(CURRENCIES.keys())
        cur_idx = cur_codes.index(st.session_state.get("currency_code", DEFAULT_CURRENCY_CODE))
        currency_code = st.selectbox(
            "Currency format",
            options=cur_codes,
            format_func=lambda c: CURRENCIES[c].label,
            index=cur_idx,
            key="ex_currency",
        )
        st.session_state["currency_code"] = currency_code
        scope_opt = st.radio(
            "Data scope",
            options=["Complete active dataset", "Current filtered analytics view"] if filters.is_active else ["Complete active dataset"],
            horizontal=False,
        )
        use_filtered = scope_opt == "Current filtered analytics view"
        include_charts = st.checkbox("Include native Excel charts", value=True, disabled=report_type.endswith(".csv"))
        include_src = st.checkbox("Include Source File & Sheet columns", value=True)

    export_df = apply_dashboard_filters(active_df, mapping, filters) if use_filtered else active_df.copy()
    active_filter_labels = filters.summary_labels() if use_filtered else []

    if use_filtered:
        st.info(
            f"**Filtered Export Selected:** **{len(export_df):,}** of **{len(active_df):,}** active records.\n\n"
            f"**Active filters:** {'; '.join(active_filter_labels) if active_filter_labels else 'None'}\n\n"
            "**Scope note:** Sales metrics reflect only the filtered records. Separate Operating Expenses and "
            "Inventory datasets are workspace-wide, so **Net Profit** is marked Unavailable on filtered exports."
        )
    else:
        st.caption(f"Export scope: **Complete active dataset ({len(export_df):,} record(s))**.")

    # Worksheet toggles
    inc_exec = inc_data = inc_sales = inc_prod = inc_cust = inc_trend = inc_dq = inc_dup = inc_hist = inc_val = True
    if report_type in ("Professional Excel Report (.xlsx)", "Full Report with Audit Logs (.xlsx)", "Data Quality Report (.xlsx)"):
        with st.expander("Customize included worksheets", expanded=(report_type != "Professional Excel Report (.xlsx)")):
            w1, w2, w3 = st.columns(3)
            default_full = report_type == "Full Report with Audit Logs (.xlsx)"
            default_dq_only = report_type == "Data Quality Report (.xlsx)"
            with w1:
                inc_exec = st.checkbox("Executive Summary", value=True)
                inc_data = st.checkbox("Detailed Data", value=not default_dq_only)
                inc_sales = st.checkbox("Sales Analysis", value=not default_dq_only)
                inc_prod = st.checkbox("Product Performance", value=not default_dq_only)
            with w2:
                inc_cust = st.checkbox("Customer Analysis", value=not default_dq_only)
                inc_trend = st.checkbox("Sales Trends", value=not default_dq_only)
                inc_dq = st.checkbox("Data Quality", value=True)
            with w3:
                inc_dup = st.checkbox("Duplicate Review", value=True)
                inc_hist = st.checkbox("Cleaning History", value=default_full or bool(history))
                inc_val = st.checkbox("Validation Log", value=default_full or default_dq_only)

    ts = datetime.now().strftime("%Y%m%d_%H%M")
    stem = safe_filename(f"{business_name or 'sheetflow'}_{report_type.split('(')[0].strip().lower().replace(' ', '_')}_{ts}", "")[:-1]

    # Build & validate export bytes
    try:
        if report_type == "Cleaned Dataset (.csv)":
            cols = get_business_columns(export_df)
            csv_df = export_df[cols].copy()
            if include_src:
                if META_SOURCE_FILE in export_df.columns:
                    csv_df["Source File"] = export_df[META_SOURCE_FILE]
                if META_SOURCE_SHEET in export_df.columns:
                    csv_df["Source Sheet"] = export_df[META_SOURCE_SHEET]
            csv_bytes = sanitize_dataframe_for_csv(csv_df).to_csv(index=False).encode("utf-8-sig")
            st.success(f"CSV ready ({len(csv_df):,} row(s), {format_file_size(len(csv_bytes))}). Formula-injection protection applied.")
            st.download_button(
                label="Download Cleaned CSV",
                data=csv_bytes,
                file_name=safe_filename(stem, ".csv"),
                mime="text/csv",
                type="primary",
            )
        elif report_type == "Cleaned Dataset (.xlsx)":
            xlsx_bytes, sheets = build_simple_excel_dataset(
                export_df, currency_code=currency_code, include_source_columns=include_src
            )
            st.success(f"Excel dataset validated and ready ({len(export_df):,} row(s), {format_file_size(len(xlsx_bytes))}).")
            st.download_button(
                label="Download Cleaned Excel (.xlsx)",
                data=xlsx_bytes,
                file_name=safe_filename(stem, ".xlsx"),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
        else:
            missing_sum, _ = inspect_missing_values(export_df)
            dup_analysis = inspect_duplicates(export_df, order_id_col=mapping.order_id)
            analytics = compute_analytics(
                active_df if use_filtered else export_df,
                mapping,
                filters=filters if use_filtered else None,
                expenses_df=st.session_state.get("expenses_df"),
                inventory_df=st.session_state.get("inventory_df"),
            )
            insights = generate_insights(
                analytics,
                dup_analysis,
                currency_code,
                int(missing_sum["Missing Count"].sum()) if not missing_sum.empty else 0,
            )
            opts = ReportOptions(
                report_title=report_title.strip() or "Business Report",
                business_name=business_name.strip(),
                currency_code=currency_code,
                include_charts=include_charts,
                include_source_columns=include_src,
                include_executive_summary=inc_exec,
                include_detailed_data=inc_data,
                include_sales_analysis=inc_sales,
                include_product_performance=inc_prod,
                include_customer_analysis=inc_cust,
                include_trends=inc_trend,
                include_data_quality=inc_dq,
                include_duplicate_review=inc_dup,
                include_cleaning_history=inc_hist,
                include_validation_log=inc_val,
                duplicates_removed_flag=st.session_state.get("duplicates_removed_flag", False),
                is_filtered_export=use_filtered,
                filter_summary=active_filter_labels,
            )
            xlsx_bytes, verified_sheets = build_executive_report(
                active_df=export_df,
                raw_row_count=len(orig_df),
                validation_results=validations,
                missing_summary_df=missing_sum,
                dup_analysis=dup_analysis,
                analytics=analytics,
                insights=insights,
                cleaning_history=history,
                options=opts,
            )
            st.success(
                f"Report generated and verified ({format_file_size(len(xlsx_bytes))}) — "
                f"{len(verified_sheets)} worksheet(s): {', '.join(verified_sheets)}."
            )
            st.download_button(
                label="Download Excel Report (.xlsx)",
                data=xlsx_bytes,
                file_name=safe_filename(stem, ".xlsx"),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
    except Exception as exc:
        st.error(f"Report generation failed: {exc}")

    render_privacy_notice()
    render_contact_action()


# =====================================================================
# PAGE 7: HELP & DOCUMENTATION
# =====================================================================
def render_help_page() -> None:
    render_topbar("Help & Documentation", f"{APP_NAME} guide, demo expectations, privacy, and troubleshooting.", [("Guide", "info")])

    c1, c2 = st.columns(2)
    with c1:
        st.markdown("#### Quick Workflow")
        st.markdown(
            """
            1. **New Workspace** — Upload one or more `.xlsx`, `.xlsm`, or `.csv` files (or load the demo dataset).
            2. **Column Mapping** — Review suggested column roles so sales, cost, expenses, and inventory calculate accurately.
            3. **Data Preview** — Search, sort, paginate, and inspect column completeness and types.
            4. **Data Cleaning** — Preview impact before applying optional cleaning steps. Undo or reset anytime.
            5. **Analytics** — Filter KPIs, inspect charts, and read deterministic business insights.
            6. **Export Report** — Download a validated, multi-sheet Excel report or cleaned dataset.
            """
        )
        st.markdown("#### Exact Duplicates vs Multi-Line Orders")
        st.markdown(
            """
            - **Exact duplicate:** Every business column matches another row (source-file metadata is ignored so cross-file copies are still detected).
            - **Multi-line order:** Two or more rows share the same `Order ID` but contain different products or quantities — preserved safely.
            """
        )
    with c2:
        st.markdown("#### Supported Formats & Limitations")
        st.markdown(
            f"""
            - Supported: `.xlsx`, `.xlsm` (values only; macros never execute), `.csv`
            - Legacy binary `.xls` files must be re-saved as `.xlsx` or `.csv`
            - Resource limits: up to **{MAX_FILE_SIZE_MB} MB/file** and **{MAX_FILES_PER_WORKSPACE} files/workspace**
            - Profit accuracy: **Gross Profit** requires cost data; **Net Profit** requires both cost data and Operating Expenses
            - Public cloud demos run on shared hosting — do not upload confidential client spreadsheets to public links
            """
        )
        st.markdown("#### Troubleshooting")
        st.markdown(
            """
            - **Garbled CSV characters?** Open *Adjust worksheet, CSV options* in **New Workspace** and switch encoding to `cp1252` or `latin-1`.
            - **Wrong Excel header row?** Set `Header row` manually (1-indexed) inside *Adjust worksheet, CSV options*.
            - **Files skipped due to columns?** Select **Allow different columns (keep all files)** if uploading unrelated report types.
            """
        )

    exp_path = DEMO_DIR / "expected_metrics.json"
    if exp_path.exists():
        st.divider()
        st.markdown("#### Fictional Demo Dataset — Documented Expected Metrics")
        st.caption("Verdant Home & Supply Co. (Mumbai Oct, Bengaluru Nov, Delhi Dec + Expenses + Inventory)")
        st.json(json.loads(exp_path.read_text(encoding="utf-8")))

    render_privacy_notice()
