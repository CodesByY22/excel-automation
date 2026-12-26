"""SheetFlow — Excel & Business Data Automation Platform.

Run locally with:
    streamlit run app.py
(or on Windows using this project's venv: .\\venv\\Scripts\\python.exe -m streamlit run app.py)
"""

from __future__ import annotations

import streamlit as st

from config import APP_NAME, DEFAULT_CURRENCY_CODE, DEFAULT_WORKSPACE_NAME, NAV_ITEMS
from sheetflow.ui.components import render_contact_action, render_sidebar_brand
from sheetflow.ui.pages import (
    render_analytics_page,
    render_cleaning_page,
    render_export_page,
    render_help_page,
    render_overview_page,
    render_preview_page,
    render_workspace_page,
)
from sheetflow.ui.styles import inject_theme_css


def _init_session_state() -> None:
    defaults = {
        "nav_page": "Overview",
        "workspace_name": DEFAULT_WORKSPACE_NAME,
        "business_name": "",
        "currency_code": DEFAULT_CURRENCY_CODE,
        "dark_mode": False,
        "raw_files": {},
        "loaded_tables": [],
        "validation_results": [],
        "merge_notes": [],
        "original_df": None,
        "active_df": None,
        "undo_stack": [],
        "cleaning_history": [],
        "duplicates_removed_flag": False,
        "expenses_file": None,
        "expenses_df": None,
        "inventory_file": None,
        "inventory_df": None,
        "is_demo": False,
        "schema_mode": "Same columns as the first file",
        "auto_detect_header": True,
        "strict_headers": True,
        "include_extra_cols": True,
        "normalize_headers": False,
        "mapping_confirmed": False,
        "low_stock_threshold": 15,
    }
    for key, val in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = val


def _reset_workspace() -> None:
    keep_theme = st.session_state.get("dark_mode", False)
    keep_currency = st.session_state.get("currency_code", DEFAULT_CURRENCY_CODE)
    st.session_state.clear()
    _init_session_state()
    st.session_state["dark_mode"] = keep_theme
    st.session_state["currency_code"] = keep_currency


def _navigate(page: str) -> None:
    if page in NAV_ITEMS:
        st.session_state["nav_page"] = page
        st.session_state["pending_nav_page"] = page
        st.rerun()


def main() -> None:
    st.set_page_config(
        page_title=f"{APP_NAME} — Business Spreadsheet Automation",
        layout="wide",
        initial_sidebar_state="expanded",
    )
    _init_session_state()

    # Apply any programmatic page change BEFORE instantiating the sidebar radio widget.
    pending_page = st.session_state.pop("pending_nav_page", None)
    if pending_page in NAV_ITEMS:
        st.session_state["sidebar_nav_radio"] = pending_page
        st.session_state["nav_page"] = pending_page
    elif "sidebar_nav_radio" not in st.session_state:
        st.session_state["sidebar_nav_radio"] = st.session_state.get("nav_page", "Overview")

    with st.sidebar:
        render_sidebar_brand()
        selected = st.radio(
            "Navigation",
            options=NAV_ITEMS,
            label_visibility="collapsed",
            key="sidebar_nav_radio",
        )
        st.session_state["nav_page"] = selected

        st.divider()
        dark_mode = st.toggle(
            "Dark mode",
            value=st.session_state.get("dark_mode", False),
            key="dark_mode_toggle",
        )
        st.session_state["dark_mode"] = dark_mode

        active_df = st.session_state.get("active_df")
        if active_df is not None and not active_df.empty:
            st.caption(f"Workspace: **{st.session_state['workspace_name']}**")
            st.caption(f"Active rows: **{len(active_df):,}**")
            if st.button("Reset Workspace", width="stretch"):
                _reset_workspace()
                st.rerun()

        render_contact_action(sidebar=True)

    inject_theme_css(dark_mode=st.session_state.get("dark_mode", False))

    page = st.session_state.get("nav_page", "Overview")
    if page == "Overview":
        render_overview_page(_navigate)
    elif page == "New Workspace":
        render_workspace_page(_navigate)
    elif page == "Data Preview":
        render_preview_page(_navigate)
    elif page == "Data Cleaning":
        render_cleaning_page(_navigate)
    elif page == "Analytics":
        render_analytics_page(_navigate)
    elif page == "Export Report":
        render_export_page(_navigate)
    elif page == "Help & Documentation":
        render_help_page()


if __name__ == "__main__":
    main()
