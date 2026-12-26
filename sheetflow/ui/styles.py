"""Clean design system CSS and crisp inline SVG icons for SheetFlow.

Supports cohesive, WCAG-AA high-contrast Light and Dark modes using CSS custom
properties, including proper contrast for blue links, info banners, pills,
buttons, inputs, expanders, tabs, and file uploaders.
"""

from __future__ import annotations

import streamlit as st


def svg_logo_mark(size: int = 28) -> str:
    return (
        f'<svg width="{size}" height="{size}" viewBox="0 0 32 32" fill="none" '
        'xmlns="http://www.w3.org/2000/svg" aria-label="SheetFlow logo">'
        '<rect width="32" height="32" rx="8" fill="#059669"/>'
        '<rect x="7" y="8" width="18" height="4" rx="1.5" fill="#FFFFFF"/>'
        '<rect x="7" y="14.5" width="10.5" height="3.5" rx="1.2" fill="#D1FAE5"/>'
        '<rect x="19.5" y="14.5" width="5.5" height="9.5" rx="1.2" fill="#FFFFFF"/>'
        '<rect x="7" y="20.5" width="10.5" height="3.5" rx="1.2" fill="#6EE7B7"/>'
        '</svg>'
    )


def svg_icon(name: str, color: str = "currentColor", size: int = 16) -> str:
    paths = {
        "upload": '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/>',
        "check": '<polyline points="20 6 9 17 4 12"/>',
        "shield": '<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/>',
        "layers": '<polygon points="12 2 2 7 12 12 22 7 12 2"/><polyline points="2 17 12 22 22 17"/><polyline points="2 12 12 17 22 12"/>',
        "chart": '<line x1="18" y1="20" x2="18" y2="10"/><line x1="12" y1="20" x2="12" y2="4"/><line x1="6" y1="20" x2="6" y2="14"/>',
        "download": '<path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="7 10 12 15 17 10"/><line x1="12" y1="15" x2="12" y2="3"/>',
        "sparkles": '<path d="M12 3l1.9 5.8a2 2 0 0 0 1.3 1.3L21 12l-5.8 1.9a2 2 0 0 0-1.3 1.3L12 21l-1.9-5.8a2 2 0 0 0-1.3-1.3L3 12l5.8-1.9a2 2 0 0 0 1.3-1.3L12 3z"/>',
        "file": '<path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><polyline points="14 2 14 8 20 8"/>',
        "alert": '<path d="M10.29 3.86L1.82 18a2 2 0 0 0 1.71 3h16.94a2 2 0 0 0 1.71-3L13.71 3.86a2 2 0 0 0-3.42 0z"/><line x1="12" y1="9" x2="12" y2="13"/><line x1="12" y1="17" x2="12.01" y2="17"/>',
        "arrow_right": '<line x1="5" y1="12" x2="19" y2="12"/><polyline points="12 5 19 12 12 19"/>',
        "lock": '<rect x="3" y="11" width="18" height="11" rx="2" ry="2"/><path d="M7 11V7a5 5 0 0 1 10 0v4"/>',
    }
    body = paths.get(name, paths["file"])
    return (
        f'<svg width="{size}" height="{size}" viewBox="0 0 24 24" fill="none" '
        f'stroke="{color}" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" '
        'style="vertical-align:middle;flex-shrink:0;">'
        f"{body}</svg>"
    )


def inject_theme_css(dark_mode: bool = False) -> None:
    """Apply high-contrast light or dark design system tokens."""
    if dark_mode:
        vars_block = """
        --sf-bg: #0B1120;
        --sf-surface: #111827;
        --sf-surface-2: #1E293B;
        --sf-border: #334155;
        --sf-text: #F1F5F9;
        --sf-text-secondary: #CBD5E1;
        --sf-text-muted: #94A3B8;
        --sf-link: #93C5FD;
        --sf-link-hover: #BFDBFE;
        --sf-accent: #34D399;
        --sf-accent-btn: #059669;
        --sf-accent-soft: #064E3B;
        --sf-accent-border: #10B981;
        --sf-blue: #93C5FD;
        --sf-blue-soft: #172554;
        --sf-blue-border: #3B82F6;
        --sf-warn: #FCD34D;
        --sf-warn-soft: #422006;
        --sf-warn-border: #F59E0B;
        --sf-err: #FCA5A5;
        --sf-err-soft: #450A0A;
        --sf-err-border: #EF4444;
        --sf-code-bg: #1E293B;
        --sf-code-text: #6EE7B7;
        --sf-shadow: 0 1px 4px rgba(0, 0, 0, 0.45);
        """
        mode_overrides = """
        .stApp,
        [data-testid="stAppViewContainer"],
        [data-testid="stMain"] {
            background-color: var(--sf-bg) !important;
            color: var(--sf-text) !important;
            color-scheme: dark;
        }
        header[data-testid="stHeader"] {
            background-color: var(--sf-bg) !important;
            color: var(--sf-text) !important;
        }
        section[data-testid="stSidebar"] {
            background-color: var(--sf-surface) !important;
            border-right: 1px solid var(--sf-border) !important;
        }

        /* Headings, prose, captions, lists */
        [data-testid="stMarkdownContainer"] h1,
        [data-testid="stMarkdownContainer"] h2,
        [data-testid="stMarkdownContainer"] h3,
        [data-testid="stMarkdownContainer"] h4,
        [data-testid="stMarkdownContainer"] p,
        [data-testid="stMarkdownContainer"] li,
        [data-testid="stMarkdownContainer"] strong,
        [data-testid="stWidgetLabel"] p,
        [data-testid="stWidgetLabel"] label,
        [data-testid="stRadio"] label,
        [data-testid="stCheckbox"] label,
        [data-testid="stToggle"] label {
            color: var(--sf-text) !important;
        }
        [data-testid="stCaptionContainer"],
        [data-testid="stCaptionContainer"] p,
        [data-testid="stCaptionContainer"] span,
        section[data-testid="stSidebar"] small,
        section[data-testid="stSidebar"] p {
            color: #CBD5E1 !important;
        }
        /* Fix dark-mode unselected radio dot contrast */
        [data-testid="stRadio"] [role="radiogroup"] label > div:first-child {
            background-color: #1E293B !important;
            border-color: #64748B !important;
        }
        [data-testid="stRadio"] [role="radiogroup"] input:checked + div {
            background-color: var(--sf-accent-btn) !important;
            border-color: var(--sf-accent-btn) !important;
        }
        hr {
            border-color: var(--sf-border) !important;
        }

        /* High-contrast links & inline code (fixes unreadable dark blue text!) */
        .stApp a,
        .stApp a:visited,
        [data-testid="stMarkdownContainer"] a {
            color: var(--sf-link) !important;
            text-decoration-color: rgba(147, 197, 253, 0.55) !important;
        }
        .stApp a:hover,
        [data-testid="stMarkdownContainer"] a:hover {
            color: var(--sf-link-hover) !important;
        }
        [data-testid="stMarkdownContainer"] code {
            background-color: var(--sf-code-bg) !important;
            color: var(--sf-code-text) !important;
            border: 1px solid var(--sf-border) !important;
            padding: 0.1em 0.35em;
            border-radius: 4px;
        }

        /* Native alerts: st.info (blue!), st.warning, st.success, st.error */
        div[data-testid="stAlert"] {
            border-radius: 8px !important;
            border: 1px solid var(--sf-border) !important;
        }
        div[data-testid="stAlertContainer"] {
            border-radius: 8px !important;
        }
        div[data-testid="stAlertContentInfo"],
        div[data-testid="stAlertContentInfo"] p,
        div[data-testid="stAlertContentInfo"] li,
        div[data-testid="stAlertContentInfo"] strong,
        div[data-testid="stAlertContentInfo"] code {
            color: #DBEAFE !important;
        }
        div[data-testid="stAlert"]:has([data-testid="stAlertContentInfo"]),
        div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentInfo"]) {
            background-color: var(--sf-blue-soft) !important;
            border: 1px solid var(--sf-blue-border) !important;
        }
        div[data-testid="stAlertContentInfo"] svg {
            fill: #93C5FD !important;
            color: #93C5FD !important;
        }
        div[data-testid="stAlertContentSuccess"],
        div[data-testid="stAlertContentSuccess"] p,
        div[data-testid="stAlertContentSuccess"] strong {
            color: #D1FAE5 !important;
        }
        div[data-testid="stAlert"]:has([data-testid="stAlertContentSuccess"]),
        div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentSuccess"]) {
            background-color: var(--sf-accent-soft) !important;
            border: 1px solid var(--sf-accent-border) !important;
        }
        div[data-testid="stAlertContentWarning"],
        div[data-testid="stAlertContentWarning"] p,
        div[data-testid="stAlertContentWarning"] strong {
            color: #FEF3C7 !important;
        }
        div[data-testid="stAlert"]:has([data-testid="stAlertContentWarning"]),
        div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentWarning"]) {
            background-color: var(--sf-warn-soft) !important;
            border: 1px solid var(--sf-warn-border) !important;
        }
        div[data-testid="stAlertContentError"],
        div[data-testid="stAlertContentError"] p,
        div[data-testid="stAlertContentError"] strong {
            color: #FEE2E2 !important;
        }
        div[data-testid="stAlert"]:has([data-testid="stAlertContentError"]),
        div[data-testid="stAlertContainer"]:has([data-testid="stAlertContentError"]) {
            background-color: var(--sf-err-soft) !important;
            border: 1px solid var(--sf-err-border) !important;
        }
        /* Fallback for generic alert text if Streamlit changes inner testid */
        div[data-testid="stAlert"] p,
        div[data-testid="stAlert"] li,
        div[data-testid="stAlert"] span,
        div[role="alert"] p,
        div[role="alert"] span {
            color: #F8FAFC !important;
        }
        div[data-testid="stAlert"] a,
        div[role="alert"] a {
            color: #93C5FD !important;
        }
        div[data-testid="stAlert"] [data-baseweb="notification"] {
            background-color: var(--sf-blue-soft) !important;
            color: #F1F5F9 !important;
        }
        [data-testid="stAlert"]:not(:has([data-testid="stAlertContentSuccess"])):not(:has([data-testid="stAlertContentWarning"])):not(:has([data-testid="stAlertContentError"])) {
            background-color: var(--sf-blue-soft) !important;
            border-color: var(--sf-blue-border) !important;
        }
        [data-testid="stMetricLabel"] p,
        [data-testid="stMetricValue"] {
            color: var(--sf-text) !important;
        }

        /* Buttons — ensure crisp contrast for primary & secondary */
        button[kind="primary"],
        [data-testid="stBaseButton-primary"] {
            background-color: var(--sf-accent-btn) !important;
            border-color: var(--sf-accent-btn) !important;
            color: #FFFFFF !important;
        }
        button[kind="primary"] *,
        [data-testid="stBaseButton-primary"] * {
            color: #FFFFFF !important;
        }
        button[kind="secondary"],
        [data-testid="stBaseButton-secondary"],
        [data-testid="stDownloadButton"] button {
            background-color: var(--sf-surface-2) !important;
            border: 1px solid var(--sf-border) !important;
            color: var(--sf-text) !important;
        }
        button[kind="secondary"] *,
        [data-testid="stBaseButton-secondary"] *,
        [data-testid="stDownloadButton"] button * {
            color: var(--sf-text) !important;
        }
        button[kind="secondary"]:hover,
        [data-testid="stBaseButton-secondary"]:hover {
            border-color: var(--sf-accent) !important;
            color: #FFFFFF !important;
        }
        button:disabled {
            opacity: 0.45 !important;
        }

        /* Inputs, Selectboxes, Multiselects, Date Inputs */
        input, textarea,
        div[data-baseweb="input"] > div,
        div[data-baseweb="select"] > div {
            background-color: var(--sf-surface-2) !important;
            color: var(--sf-text) !important;
            border-color: var(--sf-border) !important;
        }
        input::placeholder, textarea::placeholder {
            color: var(--sf-text-muted) !important;
        }
        div[data-baseweb="select"] span,
        div[data-baseweb="select"] svg {
            color: var(--sf-text) !important;
            fill: var(--sf-text) !important;
        }
        span[data-baseweb="tag"] {
            background-color: var(--sf-blue-soft) !important;
            border: 1px solid var(--sf-blue-border) !important;
            color: #DBEAFE !important;
        }
        span[data-baseweb="tag"] span {
            color: #DBEAFE !important;
        }
        div[data-baseweb="popover"],
        ul[role="listbox"] {
            background-color: var(--sf-surface) !important;
            color: var(--sf-text) !important;
            border: 1px solid var(--sf-border) !important;
        }
        li[role="option"] {
            background-color: var(--sf-surface) !important;
            color: var(--sf-text) !important;
        }
        li[role="option"]:hover,
        li[role="option"][aria-selected="true"] {
            background-color: var(--sf-surface-2) !important;
            color: #FFFFFF !important;
        }

        /* File uploader */
        [data-testid="stFileUploaderDropzone"] {
            background-color: var(--sf-surface) !important;
            border: 1px dashed var(--sf-border) !important;
            color: var(--sf-text) !important;
        }
        [data-testid="stFileUploaderDropzone"] span,
        [data-testid="stFileUploaderDropzone"] small,
        [data-testid="stFileUploaderDropzone"] p,
        [data-testid="stFileUploaderFileName"] {
            color: var(--sf-text-secondary) !important;
        }

        /* Expanders */
        [data-testid="stExpander"] {
            background-color: var(--sf-surface) !important;
            border: 1px solid var(--sf-border) !important;
            border-radius: 8px !important;
        }
        [data-testid="stExpander"] summary,
        [data-testid="stExpander"] summary p,
        [data-testid="stExpander"] summary span,
        [data-testid="stExpander"] summary svg {
            color: var(--sf-text) !important;
            fill: var(--sf-text) !important;
        }

        /* Tabs */
        button[data-baseweb="tab"] {
            color: var(--sf-text-secondary) !important;
        }
        button[data-baseweb="tab"][aria-selected="true"] {
            color: var(--sf-accent) !important;
        }
        div[data-baseweb="tab-highlight"] {
            background-color: var(--sf-accent) !important;
        }
        div[data-baseweb="tab-border"] {
            background-color: var(--sf-border) !important;
        }

        /* JSON viewer */
        [data-testid="stJson"] {
            background-color: var(--sf-surface) !important;
            border: 1px solid var(--sf-border) !important;
            border-radius: 8px !important;
            padding: 0.5rem;
        }
        /* Keep help tooltip icon visible */
        [data-testid="stTooltipIcon"] svg {
            color: var(--sf-text-secondary) !important;
            fill: var(--sf-text-secondary) !important;
        }
        /* Clean frame around Streamlit canvas dataframes */
        [data-testid="stDataFrame"] {
            border: 1px solid var(--sf-border);
            border-radius: 8px;
            overflow: hidden;
        }
        """
    else:
        vars_block = """
        --sf-bg: #FFFFFF;
        --sf-surface: #F8FAFC;
        --sf-surface-2: #F1F5F9;
        --sf-border: #E2E8F0;
        --sf-text: #0F172A;
        --sf-text-secondary: #334155;
        --sf-text-muted: #64748B;
        --sf-link: #1D4ED8;
        --sf-link-hover: #1E3A8A;
        --sf-accent: #059669;
        --sf-accent-btn: #059669;
        --sf-accent-soft: #ECFDF5;
        --sf-accent-border: rgba(5, 150, 105, 0.25);
        --sf-blue: #1D4ED8;
        --sf-blue-soft: #EFF6FF;
        --sf-blue-border: rgba(29, 78, 216, 0.25);
        --sf-warn: #B45309;
        --sf-warn-soft: #FFFBEB;
        --sf-warn-border: rgba(180, 83, 9, 0.25);
        --sf-err: #B91C1C;
        --sf-err-soft: #FEF2F2;
        --sf-err-border: rgba(185, 28, 28, 0.25);
        --sf-code-bg: #F1F5F9;
        --sf-code-text: #0F172A;
        --sf-shadow: 0 1px 2px rgba(15, 23, 42, 0.04);
        """
        mode_overrides = """
        section[data-testid="stSidebar"] {
            border-right: 1px solid var(--sf-border);
        }
        [data-testid="stDataFrame"] {
            border: 1px solid var(--sf-border);
            border-radius: 8px;
            overflow: hidden;
        }
        """

    st.markdown(
        f"""
        <style>
        :root {{
            {vars_block}
            --sf-radius: 10px;
            --sf-radius-sm: 6px;
        }}
        {mode_overrides}

        .main .block-container {{
            padding-top: 1.4rem;
            padding-bottom: 2.5rem;
            max-width: 1240px;
        }}

        /* Brand lockup in sidebar */
        .sf-brand {{
            display: flex;
            align-items: center;
            gap: 0.65rem;
            padding: 0.25rem 0 0.75rem 0;
            border-bottom: 1px solid var(--sf-border);
            margin-bottom: 0.75rem;
        }}
        .sf-brand-title {{
            font-size: 1.15rem;
            font-weight: 700;
            letter-spacing: -0.02em;
            color: var(--sf-text);
            line-height: 1.15;
        }}
        .sf-brand-tag {{
            font-size: 0.72rem;
            color: var(--sf-text-muted);
            line-height: 1.25;
            margin-top: 1px;
        }}

        /* Top workspace header */
        .sf-topbar {{
            display: flex;
            justify-content: space-between;
            align-items: center;
            flex-wrap: wrap;
            gap: 0.75rem;
            padding-bottom: 0.85rem;
            margin-bottom: 1.1rem;
            border-bottom: 1px solid var(--sf-border);
        }}
        .sf-topbar-title {{
            font-size: 1.35rem;
            font-weight: 700;
            color: var(--sf-text);
            letter-spacing: -0.02em;
            margin: 0;
        }}
        .sf-topbar-sub {{
            font-size: 0.84rem;
            color: var(--sf-text-muted);
            margin-top: 0.15rem;
        }}

        /* Status pills */
        .sf-pill {{
            display: inline-flex;
            align-items: center;
            gap: 0.35rem;
            padding: 0.22rem 0.65rem;
            border-radius: 999px;
            font-size: 0.75rem;
            font-weight: 600;
            border: 1px solid var(--sf-border);
            background: var(--sf-surface-2);
            color: var(--sf-text-secondary);
        }}
        .sf-pill-ok {{ background: var(--sf-accent-soft); color: var(--sf-accent); border-color: var(--sf-accent-border); }}
        .sf-pill-warn {{ background: var(--sf-warn-soft); color: var(--sf-warn); border-color: var(--sf-warn-border); }}
        .sf-pill-info {{ background: var(--sf-blue-soft); color: var(--sf-blue); border-color: var(--sf-blue-border); }}
        .sf-pill-err {{ background: var(--sf-err-soft); color: var(--sf-err); border-color: var(--sf-err-border); }}

        /* Welcome Hero */
        .sf-hero {{
            padding: 1.5rem 0 1.25rem 0;
            max-width: 780px;
        }}
        .sf-hero-title {{
            font-size: 2.15rem;
            font-weight: 750;
            line-height: 1.16;
            letter-spacing: -0.03em;
            color: var(--sf-text);
            margin: 0.65rem 0 0.75rem 0;
        }}
        .sf-hero-desc {{
            font-size: 1.02rem;
            line-height: 1.55;
            color: var(--sf-text-secondary);
            margin: 0;
        }}

        /* Workflow stepper */
        .sf-stepper {{
            display: flex;
            align-items: center;
            flex-wrap: wrap;
            gap: 0.5rem;
            background: var(--sf-surface);
            border: 1px solid var(--sf-border);
            border-radius: var(--sf-radius);
            padding: 0.65rem 0.9rem;
            margin: 0.9rem 0 1.15rem 0;
        }}
        .sf-step {{
            display: inline-flex;
            align-items: center;
            gap: 0.4rem;
            font-size: 0.82rem;
            font-weight: 600;
            color: var(--sf-text-muted);
        }}
        .sf-step-done {{ color: var(--sf-accent); }}
        .sf-step-active {{ color: var(--sf-text); }}
        .sf-step-dot {{
            width: 20px;
            height: 20px;
            border-radius: 999px;
            display: inline-flex;
            align-items: center;
            justify-content: center;
            font-size: 0.7rem;
            font-weight: 700;
            border: 1px solid var(--sf-border);
            background: var(--sf-bg);
            color: var(--sf-text-muted);
        }}
        .sf-step-done .sf-step-dot {{
            background: #059669;
            border-color: #059669;
            color: #FFFFFF;
        }}
        .sf-step-active .sf-step-dot {{
            border-color: var(--sf-text);
            color: var(--sf-text);
        }}
        .sf-step-sep {{ color: var(--sf-text-muted); font-size: 0.85rem; margin: 0 0.15rem; opacity: 0.6; }}

        /* KPI cards */
        .sf-kpi {{
            background: var(--sf-surface);
            border: 1px solid var(--sf-border);
            border-radius: var(--sf-radius);
            padding: 0.9rem 1rem;
            box-shadow: var(--sf-shadow);
            height: 100%;
            margin-bottom: 0.65rem;
        }}
        .sf-kpi-label {{
            font-size: 0.74rem;
            font-weight: 600;
            color: var(--sf-text-muted);
            text-transform: uppercase;
            letter-spacing: 0.03em;
        }}
        .sf-kpi-value {{
            font-size: 1.4rem;
            font-weight: 700;
            color: var(--sf-text);
            margin-top: 0.3rem;
            letter-spacing: -0.02em;
            line-height: 1.2;
        }}
        .sf-kpi-value-muted {{
            font-size: 0.98rem;
            font-weight: 600;
            color: var(--sf-text-muted);
            margin-top: 0.45rem;
        }}
        .sf-kpi-note {{
            font-size: 0.76rem;
            color: var(--sf-text-secondary);
            margin-top: 0.25rem;
        }}

        /* Subtle info surface */
        .sf-card {{
            background: var(--sf-surface);
            border: 1px solid var(--sf-border);
            border-radius: var(--sf-radius);
            padding: 1rem 1.15rem;
            margin-bottom: 0.85rem;
        }}
        .sf-card-title {{
            font-size: 0.92rem;
            font-weight: 700;
            color: var(--sf-text);
            margin: 0 0 0.35rem 0;
            display: flex;
            align-items: center;
            gap: 0.35rem;
        }}
        .sf-card-title svg {{
            stroke: var(--sf-accent);
        }}
        .sf-card-body {{
            font-size: 0.84rem;
            color: var(--sf-text-secondary);
            line-height: 1.5;
            margin: 0;
        }}

        /* Insight list rows */
        .sf-insight {{
            border: 1px solid var(--sf-border);
            border-left: 3px solid var(--sf-blue);
            border-radius: var(--sf-radius-sm);
            padding: 0.72rem 0.95rem;
            margin-bottom: 0.55rem;
            background: var(--sf-surface);
        }}
        .sf-insight-positive {{ border-left-color: var(--sf-accent); }}
        .sf-insight-warning {{ border-left-color: var(--sf-warn); }}
        .sf-insight-cat {{
            font-size: 0.7rem;
            font-weight: 700;
            text-transform: uppercase;
            letter-spacing: 0.04em;
            color: var(--sf-text-muted);
        }}
        .sf-insight-head {{
            font-size: 0.9rem;
            font-weight: 600;
            color: var(--sf-text);
            margin: 0.15rem 0;
        }}
        .sf-insight-ev {{
            font-size: 0.79rem;
            color: var(--sf-text-secondary);
        }}

        /* Privacy notice footer */
        .sf-privacy {{
            display: flex;
            gap: 0.55rem;
            align-items: flex-start;
            background: var(--sf-surface);
            border: 1px solid var(--sf-border);
            border-radius: var(--sf-radius-sm);
            padding: 0.72rem 0.95rem;
            font-size: 0.79rem;
            color: var(--sf-text-secondary);
            line-height: 1.48;
            margin-top: 1.15rem;
        }}
        .sf-privacy strong {{ color: var(--sf-text); }}
        .sf-privacy svg {{ stroke: var(--sf-text-muted); margin-top: 2px; }}

        @media (max-width: 768px) {{
            .sf-hero-title {{ font-size: 1.65rem; }}
            .sf-kpi-value {{ font-size: 1.2rem; }}
        }}
        </style>
        """,
        unsafe_allow_html=True,
    )
