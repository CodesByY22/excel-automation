"""Reusable UI components for SheetFlow."""

from __future__ import annotations

import html
from typing import Optional, Sequence

import streamlit as st

from config import APP_NAME, APP_TAGLINE, CONTACT_LABEL, CONTACT_URL, WORKFLOW_STEPS
from sheetflow.insights import BusinessInsight
from sheetflow.ui.styles import svg_icon, svg_logo_mark


def render_sidebar_brand() -> None:
    st.markdown(
        f"""
        <div class="sf-brand">
            {svg_logo_mark(30)}
            <div>
                <div class="sf-brand-title">{html.escape(APP_NAME)}</div>
                <div class="sf-brand-tag">{html.escape(APP_TAGLINE)}</div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_topbar(
    title: str,
    subtitle: str,
    pills: Sequence[tuple[str, str]] = (),
) -> None:
    """Render top header with workspace context and status pills.

    pills: sequence of (text, variant) where variant is 'ok'|'warn'|'info'|'err'|''.
    """
    pills_html = "".join(
        f'<span class="sf-pill {f"sf-pill-{v}" if v else ""}">{html.escape(txt)}</span>'
        for txt, v in pills
    )
    st.markdown(
        f"""
        <div class="sf-topbar">
            <div>
                <div class="sf-topbar-title">{html.escape(title)}</div>
                <div class="sf-topbar-sub">{html.escape(subtitle)}</div>
            </div>
            <div style="display:flex;gap:0.45rem;flex-wrap:wrap;align-items:center;">{pills_html}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_workflow_stepper(completed_count: int = 0, active_index: int = 0) -> None:
    """Render Upload → Validate → Clean → Analyze → Export horizontal stepper."""
    parts = []
    for idx, label in enumerate(WORKFLOW_STEPS):
        if idx < completed_count:
            cls = "sf-step sf-step-done"
            dot = svg_icon("check", "#FFFFFF", 11)
        elif idx == active_index:
            cls = "sf-step sf-step-active"
            dot = str(idx + 1)
        else:
            cls = "sf-step"
            dot = str(idx + 1)
        parts.append(f'<span class="{cls}"><span class="sf-step-dot">{dot}</span>{html.escape(label)}</span>')
        if idx < len(WORKFLOW_STEPS) - 1:
            parts.append('<span class="sf-step-sep">→</span>')
    st.markdown(f'<div class="sf-stepper">{"".join(parts)}</div>', unsafe_allow_html=True)


def render_kpi_card(
    label: str,
    value: str,
    note: str = "",
    unavailable: bool = False,
) -> None:
    val_cls = "sf-kpi-value-muted" if unavailable else "sf-kpi-value"
    note_html = f'<div class="sf-kpi-note">{html.escape(note)}</div>' if note else ""
    st.markdown(
        f"""
        <div class="sf-kpi">
            <div class="sf-kpi-label">{html.escape(label)}</div>
            <div class="{val_cls}">{html.escape(value)}</div>
            {note_html}
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_insight_row(insight: BusinessInsight) -> None:
    sev_cls = {
        "positive": "sf-insight sf-insight-positive",
        "warning": "sf-insight sf-insight-warning",
    }.get(insight.severity, "sf-insight")
    st.markdown(
        f"""
        <div class="{sev_cls}">
            <div class="sf-insight-cat">{html.escape(insight.category)}</div>
            <div class="sf-insight-head">{html.escape(insight.headline)}</div>
            <div class="sf-insight-ev">{html.escape(insight.evidence)}</div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_info_card(title: str, body: str, icon_name: Optional[str] = None) -> None:
    icon_html = f"{svg_icon(icon_name, 'currentColor', 16)}" if icon_name else ""
    st.markdown(
        f"""
        <div class="sf-card">
            <div class="sf-card-title">{icon_html}{html.escape(title)}</div>
            <p class="sf-card-body">{html.escape(body)}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_privacy_notice() -> None:
    st.markdown(
        f"""
        <div class="sf-privacy">
            {svg_icon("lock", "currentColor", 15)}
            <div>
                <strong>Privacy &amp; Session-Based Processing:</strong> All calculations run in
                temporary session memory with no external APIs or persistent databases. When run on
                your own computer, files stay on your machine. When accessed via a cloud deployment
                (such as Streamlit Community Cloud), processing occurs on Streamlit&rsquo;s cloud
                servers &mdash; avoid uploading confidential customer spreadsheets to public links
                and reset your workspace when done.
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_contact_action(sidebar: bool = False) -> None:
    """Render configurable Request Custom Automation contact button without hardcoded details."""
    if CONTACT_URL:
        st.link_button(
            CONTACT_LABEL,
            CONTACT_URL,
            width="stretch" if sidebar else "content",
        )
    elif not sidebar:
        st.caption(
            f"**{CONTACT_LABEL}:** Configure `SHEETFLOW_CONTACT_URL` (e.g., `mailto:` or booking URL) "
            "or update `CONTACT_URL` in `config.py`."
        )
