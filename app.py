"""Aplicación Streamlit: Control de Horas Extra, Días y Compensaciones."""

from __future__ import annotations

import calendar
from datetime import date, datetime, timedelta
from pathlib import Path
import sys
from typing import Any

import pandas as pd
import streamlit as st

APP_DIR = Path(__file__).resolve().parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

import db  # noqa: E402
import email_service  # noqa: E402
from utils import (  # noqa: E402
    MONTH_NAMES_ES,
    build_month_calendar_html,
    format_amount,
    format_date_es,
    generate_excel_report,
    iter_dates_between,
    time_slot_options,
    upcoming_saturdays,
)

# ---------------------------------------------------------------------------
# Configuración de página y estilos
# ---------------------------------------------------------------------------

st.set_page_config(
    page_title="Control de Horas Extra y Compensaciones",
    page_icon="⏱️",
    layout="wide",
    initial_sidebar_state="expanded",
)

CUSTOM_CSS = """
<style>
    .block-container {
        padding-top: 1.4rem;
        padding-bottom: 2.5rem;
        max-width: 1280px;
    }
    .hero-banner {
        background: linear-gradient(135deg, #0F172A 0%, #1E3A8A 100%);
        color: #FFFFFF;
        padding: 1.35rem 1.65rem;
        border-radius: 14px;
        margin-bottom: 1.25rem;
        box-shadow: 0 4px 16px rgba(15, 23, 42, 0.12);
    }
    .hero-banner h1 {
        margin: 0;
        font-size: 1.55rem;
        font-weight: 700;
        color: #FFFFFF;
        letter-spacing: -0.01em;
    }
    .hero-banner p {
        margin: 0.3rem 0 0 0;
        font-size: 0.92rem;
        color: #CBD5E1;
    }
    .kpi-card {
        background: #FFFFFF;
        border: 1px solid #E2E8F0;
        border-radius: 12px;
        padding: 1rem 1.15rem;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.04);
        height: 100%;
    }
    .kpi-label {
        font-size: 0.78rem;
        font-weight: 600;
        text-transform: uppercase;
        letter-spacing: 0.04em;
        color: #64748B;
        margin-bottom: 0.25rem;
    }
    .kpi-value {
        font-size: 1.65rem;
        font-weight: 800;
        color: #0F172A;
        line-height: 1.15;
    }
    .kpi-sub {
        font-size: 0.8rem;
        color: #64748B;
        margin-top: 0.3rem;
    }
    .bucket-card {
        background: #FFFFFF;
        border-radius: 12px;
        padding: 1rem 1.15rem;
        border: 1px solid #E2E8F0;
        border-left: 5px solid #2563EB;
        box-shadow: 0 1px 4px rgba(15, 23, 42, 0.05);
    }
    .bucket-horas { border-left-color: #2563EB; }
    .bucket-dia { border-left-color: #059669; }
    .bucket-sabado { border-left-color: #7C3AED; }
    .bucket-title {
        font-size: 0.8rem;
        font-weight: 700;
        text-transform: uppercase;
        letter-spacing: 0.03em;
        color: #475569;
    }
    .bucket-val {
        font-size: 1.6rem;
        font-weight: 800;
        color: #0F172A;
        margin: 0.2rem 0;
    }
    .bucket-meta {
        font-size: 0.78rem;
        color: #64748B;
    }
    .badge {
        display: inline-block;
        padding: 0.16rem 0.55rem;
        border-radius: 999px;
        font-size: 0.75rem;
        font-weight: 600;
        margin-right: 0.3rem;
    }
    .badge-horas { background: #DBEAFE; color: #1E40AF; }
    .badge-dia { background: #D1FAE5; color: #065F46; }
    .badge-sabado { background: #EDE9FE; color: #5B21B6; }
    .badge-pendiente { background: #FEF3C7; color: #92400E; }
    .badge-aprobado { background: #D1FAE5; color: #065F46; }
    .badge-rechazado { background: #FEE2E2; color: #991B1B; }
    .badge-cancelado { background: #E2E8F0; color: #475569; }
    .legend-bar {
        display: flex;
        flex-wrap: wrap;
        gap: 0.75rem;
        margin: 0.4rem 0 0.7rem 0;
        font-size: 0.8rem;
        color: #334155;
    }
    .legend-item {
        display: inline-flex;
        align-items: center;
        gap: 0.35rem;
    }
    .legend-dot {
        width: 11px;
        height: 11px;
        border-radius: 3px;
        display: inline-block;
    }
    .cal-wrapper {
        overflow-x: auto;
        border-radius: 12px;
        border: 1px solid #CBD5E1;
        background: #FFFFFF;
        box-shadow: 0 2px 8px rgba(15, 23, 42, 0.04);
    }
    .cal-grid {
        display: grid;
        grid-template-columns: repeat(7, minmax(112px, 1fr));
        width: 100%;
    }
    .cal-dow {
        background: #0F172A;
        color: #F8FAFC;
        font-size: 0.78rem;
        font-weight: 700;
        text-transform: uppercase;
        text-align: center;
        padding: 0.55rem 0.25rem;
        border-right: 1px solid #334155;
    }
    .cal-dow:last-child { border-right: none; }
    .cal-weekend-hdr { background: #1E293B; color: #E2E8F0; }
    .cal-cell {
        min-height: 92px;
        padding: 0.38rem;
        border-right: 1px solid #E2E8F0;
        border-bottom: 1px solid #E2E8F0;
        background: #FFFFFF;
        display: flex;
        flex-direction: column;
        gap: 0.25rem;
    }
    .cal-cell:nth-child(7n) { border-right: none; }
    .cal-outside { background: #F1F5F9; opacity: 0.55; }
    .cal-sat { background: #FAF5FF; }
    .cal-sun { background: #F8FAFC; }
    .cal-today { box-shadow: inset 0 0 0 2px #2563EB; }
    .cal-full-blocked { background: #FFFBEB; }
    .cal-day-hdr {
        display: flex;
        align-items: center;
        justify-content: space-between;
    }
    .cal-day-num {
        font-size: 0.82rem;
        font-weight: 700;
        color: #1E293B;
    }
    .cal-today .cal-day-num {
        background: #2563EB;
        color: #FFFFFF;
        border-radius: 999px;
        padding: 0.05rem 0.42rem;
    }
    .cal-sat-tag {
        font-size: 0.62rem;
        font-weight: 700;
        color: #6D28D9;
        background: #EDE9FE;
        padding: 0.05rem 0.3rem;
        border-radius: 4px;
    }
    .cal-chips {
        display: flex;
        flex-direction: column;
        gap: 0.22rem;
    }
    .cal-chip {
        border-radius: 6px;
        padding: 0.2rem 0.35rem;
        font-size: 0.7rem;
        line-height: 1.2;
        border-left: 3px solid #64748B;
        display: flex;
        flex-direction: column;
    }
    .cal-chip-top { font-weight: 700; color: #0F172A; }
    .cal-chip-time { font-size: 0.66rem; color: #334155; }
    .chip-horas { background: #EFF6FF; border-left-color: #2563EB; }
    .chip-dia { background: #ECFDF5; border-left-color: #059669; }
    .chip-sabado { background: #F5F3FF; border-left-color: #7C3AED; }
    .chip-pendiente { border-style: dashed; border-top: 1px dashed #D97706; border-right: 1px dashed #D97706; border-bottom: 1px dashed #D97706; }
    .chip-aprobado { border-top: 1px solid #CBD5E1; border-right: 1px solid #CBD5E1; border-bottom: 1px solid #CBD5E1; }
    .role-pill {
        padding: 0.45rem 0.75rem;
        border-radius: 10px;
        font-size: 0.84rem;
        font-weight: 600;
        margin-bottom: 0.45rem;
    }
    .role-auth { background: #DBEAFE; color: #1E40AF; border: 1px solid #93C5FD; }
</style>
"""

st.markdown(CUSTOM_CSS, unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# Inicialización de BD y sesión (sin pantalla de bloqueo inicial)
# ---------------------------------------------------------------------------

db.init_db()

if "auth_user" not in st.session_state:
    st.session_state.auth_user = None  # None o nombre de usuario autorizado (ej. "rfuentes")


def is_authorized() -> bool:
    return bool(st.session_state.auth_user)


def current_actor() -> str:
    return st.session_state.auth_user or "sistema"


def _cat_badge_html(category: str) -> str:
    if category == db.CATEGORY_HORAS:
        return '<span class="badge badge-horas">⏱️ Horas</span>'
    if category == db.CATEGORY_DIA_SABADO:
        return '<span class="badge badge-sabado">🟣 Sábado</span>'
    return '<span class="badge badge-dia">🟢 Día L-V</span>'


def _status_badge_html(status: str) -> str:
    label = db.STATUS_LABELS.get(status, status)
    icons = {
        db.STATUS_PENDIENTE: "⏳",
        db.STATUS_APROBADO: "🔒",
        db.STATUS_RECHAZADO: "✖",
        db.STATUS_CANCELADO: "⊘",
    }
    return f'<span class="badge badge-{status}">{icons.get(status, "")} {label}</span>'


def render_hero(title: str, subtitle: str) -> None:
    st.markdown(
        f'<div class="hero-banner"><h1>{title}</h1><p>{subtitle}</p></div>',
        unsafe_allow_html=True,
    )


def render_balance_cards(balances: dict[str, dict[str, float]]) -> None:
    c1, c2, c3 = st.columns(3)
    specs = [
        (c1, db.CATEGORY_HORAS, "bucket-horas", "⏱️ Horas extra (solo compensan horas)"),
        (c2, db.CATEGORY_DIA_REGULAR, "bucket-dia", "📅 Días entre semana L-V (solo días L-V)"),
        (c3, db.CATEGORY_DIA_SABADO, "bucket-sabado", "🗓️ Sábados (solo compensan sábados)"),
    ]
    for col, cat, css_cls, title in specs:
        b = balances[cat]
        avail_txt = format_amount(b["available"], cat)
        earned_txt = format_amount(b["earned"], cat)
        pend_txt = format_amount(b["pending"], cat)
        appr_txt = format_amount(b["approved"], cat)
        with col:
            st.markdown(
                f"""
                <div class="bucket-card {css_cls}">
                    <div class="bucket-title">{title}</div>
                    <div class="bucket-val">{avail_txt}</div>
                    <div class="bucket-meta">
                        Ganado: <b>{earned_txt}</b> · Pendiente: <b>{pend_txt}</b> · Aprobado: <b>{appr_txt}</b>
                    </div>
                </div>
                """,
                unsafe_allow_html=True,
            )


def render_date_locks_preview(target_date: date) -> list[dict[str, Any]]:
    blocks = db.get_blocks_for_date(target_date)
    if not blocks:
        st.success(f"✅ El **{format_date_es(target_date)}** no tiene bloqueos activos.")
        return blocks
    st.warning(f"🔒 Bloqueos activos el **{format_date_es(target_date)}** (no disponibles para otros trabajadores):")
    for blk in blocks:
        if blk["category"] in db.FULL_DAY_CATEGORIES:
            rango = f"Día completo ({db.CATEGORY_SHORT_LABELS[blk['category']]})"
        else:
            rango = f"{blk['start_time']} – {blk['end_time']}"
        st.markdown(
            f"- {_status_badge_html(blk['status'])} **{blk['employee_name']}** — {rango}",
            unsafe_allow_html=True,
        )
    return blocks


def render_auth_box(key_prefix: str, description: str) -> None:
    """Caja compacta de inicio de sesión únicamente para registrar tiempo extra y aprobar."""
    st.info(f"🔐 {description}")
    with st.form(f"auth_form_{key_prefix}"):
        c1, c2 = st.columns(2)
        with c1:
            user_in = st.text_input("Usuario", placeholder="rfuentes", key=f"u_{key_prefix}")
        with c2:
            pw_in = st.text_input("Contraseña", type="password", key=f"p_{key_prefix}")
        if st.form_submit_button("Ingresar", type="primary"):
            if db.verify_credentials(user_in, pw_in):
                st.session_state.auth_user = user_in.strip()
                st.success(f"Sesión iniciada como {st.session_state.auth_user}.")
                st.rerun()
            else:
                st.error("Usuario o contraseña incorrectos.")


# ---------------------------------------------------------------------------
# Diálogos con doble confirmación (@st.dialog)
# ---------------------------------------------------------------------------

@st.dialog("⚠️ Confirmar baja de empleado")
def dialog_deactivate_employee(emp_id: int) -> None:
    summary = db.get_employee_summary_for_removal(emp_id)
    emp = summary["employee"]
    bal = summary["balances"]

    st.error(
        f"Estás por **retirar (dar de baja)** a **{emp['full_name']}** de la lista de empleados activos."
    )
    st.markdown(
        f"""
        - **Horas disponibles:** `{format_amount(bal[db.CATEGORY_HORAS]['available'], db.CATEGORY_HORAS)}`
        - **Días L-V disponibles:** `{format_amount(bal[db.CATEGORY_DIA_REGULAR]['available'], db.CATEGORY_DIA_REGULAR)}`
        - **Sábados disponibles:** `{format_amount(bal[db.CATEGORY_DIA_SABADO]['available'], db.CATEGORY_DIA_SABADO)}`
        - **Registros históricos:** {summary['overtime_count']} de tiempo extra · {summary['request_count']} solicitudes
        """
    )
    if summary["pending_count"] > 0:
        st.warning(
            f"Este empleado tiene **{summary['pending_count']} solicitud(es) pendiente(s)** que seguirán bloqueando "
            "sus horarios hasta que las revises o canceles en *Solicitudes y Bloqueos*."
        )
    st.info(
        "El historial **NO se borrará**. Podrás reactivar a este empleado cuando lo necesites desde *Empleados retirados*."
    )

    check_ok = st.checkbox(
        f"Confirmo que deseo retirar a **{emp['full_name']}** de la lista activa.",
        key=f"dlg_deact_chk_{emp_id}",
    )
    typed_name = st.text_input(
        f"Para doble confirmación, escribe exactamente: {emp['full_name']}",
        key=f"dlg_deact_txt_{emp_id}",
    )

    c1, c2 = st.columns(2)
    with c1:
        if st.button("Cancelar", width="stretch"):
            st.rerun()
    with c2:
        name_matches = typed_name.strip().lower() == emp["full_name"].strip().lower()
        if st.button(
            "Confirmar retiro",
            type="primary",
            disabled=not (check_ok and name_matches),
            width="stretch",
        ):
            try:
                db.deactivate_employee(emp_id, actor=current_actor())
                st.success(f"Empleado '{emp['full_name']}' retirado correctamente.")
                st.rerun()
            except db.DomainError as exc:
                st.error(str(exc))


@st.dialog("🗑️ Eliminar empleado definitivamente")
def dialog_delete_employee_perm(emp_id: int) -> None:
    summary = db.get_employee_summary_for_removal(emp_id)
    emp = summary["employee"]

    st.error(
        f"Esta acción es **irreversible**. Se eliminará por completo a **{emp['full_name']}** de la base de datos."
    )
    check_ok = st.checkbox(
        "Entiendo que esta eliminación no se puede deshacer.",
        key=f"dlg_del_chk_{emp_id}",
    )
    typed_name = st.text_input(
        f"Escribe exactamente el nombre para confirmar: {emp['full_name']}",
        key=f"dlg_del_txt_{emp_id}",
    )
    c1, c2 = st.columns(2)
    with c1:
        if st.button("Cancelar", width="stretch"):
            st.rerun()
    with c2:
        name_matches = typed_name.strip().lower() == emp["full_name"].strip().lower()
        if st.button(
            "Eliminar definitivamente",
            type="primary",
            disabled=not (check_ok and name_matches),
            width="stretch",
        ):
            try:
                db.delete_employee_permanently(emp_id, actor=current_actor())
                st.success(f"Empleado '{emp['full_name']}' eliminado definitivamente.")
                st.rerun()
            except db.DomainError as exc:
                st.error(str(exc))


@st.dialog("🔄 Reactivar empleado")
def dialog_reactivate_employee(emp_id: int) -> None:
    emp = db.get_employee(emp_id)
    if not emp:
        st.error("Empleado no encontrado.")
        return
    st.info(f"¿Deseas reactivar a **{emp['full_name']}**? Recuperará su acceso y saldos históricos.")
    check_ok = st.checkbox("Sí, confirmo la reactivación.", key=f"dlg_react_chk_{emp_id}")
    c1, c2 = st.columns(2)
    with c1:
        if st.button("Cancelar", width="stretch"):
            st.rerun()
    with c2:
        if st.button("Reactivar", type="primary", disabled=not check_ok, width="stretch"):
            try:
                db.reactivate_employee(emp_id, actor=current_actor())
                st.rerun()
            except db.DomainError as exc:
                st.error(str(exc))


# ---------------------------------------------------------------------------
# Sidebar y navegación
# ---------------------------------------------------------------------------

cfg = db.get_config()
ORG_NAME = cfg.get("org_name", "Control de Horas Extra")

PAGES = [
    "📅 Saldos y Calendario",
    "🗓️ Solicitar Compensación",
    "➕ Registrar Tiempo Extra",
    "✅ Solicitudes y Bloqueos",
    "⚙️ Empleados y Ajustes",
]

with st.sidebar:
    st.markdown(f"### ⏱️ {ORG_NAME}")
    st.caption("Banco de horas, días L-V y sábados")

    selected_page = st.radio(
        "Navegación",
        PAGES,
        label_visibility="collapsed",
    )

    st.divider()
    st.caption(
        "**Reglas de compensación:**\n"
        "- 🔵 Horas → solo horas\n"
        "- 🟢 Días L-V → solo días L-V\n"
        "- 🟣 Sábados → solo sábados"
    )

    if is_authorized():
        st.markdown(
            f'<div class="role-pill role-auth">🛡️ Autorizado: {st.session_state.auth_user}</div>',
            unsafe_allow_html=True,
        )
        if st.button("Cerrar sesión", key="sidebar_logout", width="stretch"):
            st.session_state.auth_user = None
            st.rerun()
    else:
        with st.expander("🔐 Acceso registro / aprobación"):
            with st.form("sidebar_login_form"):
                u_side = st.text_input("Usuario", placeholder="rfuentes", key="side_u")
                p_side = st.text_input("Contraseña", type="password", key="side_p")
                if st.form_submit_button("Ingresar", width="stretch", type="primary"):
                    if db.verify_credentials(u_side, p_side):
                        st.session_state.auth_user = u_side.strip()
                        st.rerun()
                    else:
                        st.error("Usuario o contraseña incorrectos.")


# ---------------------------------------------------------------------------
# PÁGINA 1: Saldos y Calendario
# ---------------------------------------------------------------------------

def page_saldos_calendario() -> None:
    render_hero(
        f"📅 {ORG_NAME} — Saldos y Disponibilidad",
        "Consulta los saldos separados (horas, días entre semana y sábados) y revisa qué horarios ya están bloqueados.",
    )

    active_emps = db.list_employees(include_inactive=False)
    balances_list = db.get_all_employee_balances(include_inactive=False)
    pending_reqs = db.list_compensation_requests(status=db.STATUS_PENDIENTE)

    today = date.today()
    month_first = today.replace(day=1)
    month_last = today.replace(day=calendar.monthrange(today.year, today.month)[1])
    blocks_this_month = db.list_compensation_requests(
        statuses=db.ACTIVE_BLOCK_STATUSES,
        date_from=month_first,
        date_to=month_last,
    )

    total_h_disp = round(sum(b["horas_available"] for b in balances_list), 2)
    total_d_disp = round(sum(b["dia_regular_available"] for b in balances_list), 2)
    total_s_disp = round(sum(b["dia_sabado_available"] for b in balances_list), 2)

    k1, k2, k3, k4 = st.columns(4)
    kpis = [
        (k1, "Empleados activos", f"{len(active_emps)}", "En plantilla actual"),
        (k2, "Solicitudes pendientes", f"{len(pending_reqs)}", "Horarios ya bloqueados"),
        (k3, "Bloqueos este mes", f"{len(blocks_this_month)}", f"{MONTH_NAMES_ES[today.month]} {today.year}"),
        (
            k4,
            "Saldo global disponible",
            f"{total_h_disp:g} h",
            f"{total_d_disp:g} días L-V · {total_s_disp:g} sábados",
        ),
    ]
    for col, lbl, val, sub in kpis:
        with col:
            st.markdown(
                f"""
                <div class="kpi-card">
                    <div class="kpi-label">{lbl}</div>
                    <div class="kpi-value">{val}</div>
                    <div class="kpi-sub">{sub}</div>
                </div>
                """,
                unsafe_allow_html=True,
            )

    st.markdown("### 🗓️ Calendario de horarios y días bloqueados")
    col_m, col_y, _ = st.columns([1.4, 1, 2.6])
    with col_m:
        sel_month = st.selectbox(
            "Mes",
            options=list(range(1, 13)),
            index=today.month - 1,
            format_func=lambda m: MONTH_NAMES_ES[m],
        )
    with col_y:
        year_opts = list(range(today.year - 1, today.year + 3))
        sel_year = st.selectbox("Año", options=year_opts, index=year_opts.index(today.year))

    first_of_sel = date(sel_year, sel_month, 1)
    last_of_sel = date(sel_year, sel_month, calendar.monthrange(sel_year, sel_month)[1])
    cal_blocks = db.list_compensation_requests(
        statuses=db.ACTIVE_BLOCK_STATUSES,
        date_from=first_of_sel - timedelta(days=7),
        date_to=last_of_sel + timedelta(days=7),
    )

    st.markdown(
        """
        <div class="legend-bar">
            <span class="legend-item"><span class="legend-dot" style="background:#2563EB"></span>Horas</span>
            <span class="legend-item"><span class="legend-dot" style="background:#059669"></span>Día L-V completo</span>
            <span class="legend-item"><span class="legend-dot" style="background:#7C3AED"></span>Sábado completo</span>
            <span class="legend-item">⏳ Pendiente (ya bloqueado)</span>
            <span class="legend-item">🔒 Aprobado (bloqueado)</span>
        </div>
        """,
        unsafe_allow_html=True,
    )
    st.markdown(build_month_calendar_html(sel_year, sel_month, cal_blocks), unsafe_allow_html=True)

    st.markdown("### 👥 Saldos por empleado")
    if not balances_list:
        st.info("Todavía no hay empleados registrados. Puedes agregarlos en **⚙️ Empleados y Ajustes**.")
        return

    search = st.text_input("🔎 Buscar empleado o área", placeholder="Ej. Carlos, Ventas, Taller...")
    filtered = balances_list
    if search.strip():
        q = search.strip().lower()
        filtered = [
            b
            for b in balances_list
            if q in b["full_name"].lower() or q in (b["department"] or "").lower()
        ]

    if not filtered:
        st.warning("No se encontraron empleados con ese criterio.")
        return

    rows = [
        {
            "Empleado": b["full_name"],
            "Área": b["department"] or "-",
            "Horas disp.": b["horas_available"],
            "Horas pend.": b["horas_pending"],
            "Horas ganadas": b["horas_earned"],
            "Días L-V disp.": b["dia_regular_available"],
            "Días L-V pend.": b["dia_regular_pending"],
            "Días L-V ganados": b["dia_regular_earned"],
            "Sábados disp.": b["dia_sabado_available"],
            "Sábados pend.": b["dia_sabado_pending"],
            "Sábados ganados": b["dia_sabado_earned"],
        }
        for b in filtered
    ]
    st.dataframe(
        pd.DataFrame(rows),
        width="stretch",
        hide_index=True,
        column_config={
            "Horas disp.": st.column_config.NumberColumn(format="%.2f h"),
            "Horas pend.": st.column_config.NumberColumn(format="%.2f h"),
            "Horas ganadas": st.column_config.NumberColumn(format="%.2f h"),
            "Días L-V disp.": st.column_config.NumberColumn(format="%.0f d"),
            "Días L-V pend.": st.column_config.NumberColumn(format="%.0f d"),
            "Días L-V ganados": st.column_config.NumberColumn(format="%.0f d"),
            "Sábados disp.": st.column_config.NumberColumn(format="%.0f sáb"),
            "Sábados pend.": st.column_config.NumberColumn(format="%.0f sáb"),
            "Sábados ganados": st.column_config.NumberColumn(format="%.0f sáb"),
        },
    )


# ---------------------------------------------------------------------------
# PÁGINA 2: Solicitar Compensación (libre, sin contraseña)
# ---------------------------------------------------------------------------

def page_solicitar_compensacion() -> None:
    render_hero(
        "🗓️ Solicitar Tiempo en Compensación",
        "Elige tu nombre, selecciona tu horario o día y envía tu solicitud. Quedará bloqueada de inmediato.",
    )

    active_emps = db.list_employees(include_inactive=False)
    if not active_emps:
        st.info("Aún no hay empleados registrados. Agrega empleados en **⚙️ Empleados y Ajustes**.")
        return

    emp_map = {e["id"]: e for e in active_emps}
    emp_id = st.selectbox(
        "1. Selecciona tu nombre",
        options=list(emp_map.keys()),
        format_func=lambda eid: (
            f"{emp_map[eid]['full_name']} ({emp_map[eid]['department']})"
            if emp_map[eid]["department"]
            else emp_map[eid]["full_name"]
        ),
    )

    balances = db.get_employee_balances(emp_id)
    render_balance_cards(balances)
    st.markdown("")

    st.markdown("#### 2. Elige qué tipo de compensación deseas solicitar")
    category = st.radio(
        "Apartado a compensar",
        options=list(db.ALL_CATEGORIES),
        format_func=lambda c: {
            db.CATEGORY_HORAS: "⏱️ Horas (descuenta de tu saldo de horas)",
            db.CATEGORY_DIA_REGULAR: "📅 Día(s) entre semana L-V (descuenta de días L-V)",
            db.CATEGORY_DIA_SABADO: "🗓️ Día sábado (descuenta de sábados)",
        }[c],
        horizontal=True,
    )

    avail = balances[category]["available"]
    if avail <= 0:
        st.warning(
            f"Actualmente no tienes saldo disponible en **{db.CATEGORY_LABELS[category]}**. "
            "Recuerda que cada apartado es independiente."
        )

    time_opts = time_slot_options("06:00", "22:00", 30)
    default_start = cfg.get("work_start_hour", "08:00")

    req_dates: list[date] = []
    start_time_sel: str | None = None
    end_time_sel: str | None = None

    if category == db.CATEGORY_HORAS:
        col_d, col_s, col_e = st.columns([1.2, 1, 1])
        with col_d:
            d_single = st.date_input("Fecha", value=date.today() + timedelta(days=1), key="comp_h_date")
        with col_s:
            idx_s = time_opts.index(default_start) if default_start in time_opts else 4
            start_time_sel = st.selectbox("Hora inicio", time_opts, index=idx_s, key="comp_h_start")
        with col_e:
            cand_end = time_opts[min(idx_s + 2, len(time_opts) - 1)]
            idx_e = time_opts.index(cand_end) if cand_end in time_opts else min(idx_s + 2, len(time_opts) - 1)
            end_time_sel = st.selectbox("Hora fin", time_opts, index=idx_e, key="comp_h_end")

        req_dates = [d_single]
        render_date_locks_preview(d_single)

        if start_time_sel and end_time_sel:
            try:
                hrs = db.hours_between(start_time_sel, end_time_sel)
                st.caption(f"Duración solicitada: **{hrs:g} h** · Tu saldo disponible: **{avail:g} h**")
            except db.DomainError as exc:
                st.error(str(exc))

    elif category == db.CATEGORY_DIA_REGULAR:
        modo = st.radio("Selección de fecha", ["Un solo día", "Rango de días (L-V)"], horizontal=True, key="comp_d_mode")
        if modo == "Un solo día":
            d_single = st.date_input("Fecha a solicitar (Lunes a Viernes)", value=date.today() + timedelta(days=1), key="comp_d_single")
            if d_single.weekday() == 5:
                st.error("Esta fecha es **sábado**. Para sábados debes usar el apartado **Día sábado**.")
            elif d_single.weekday() == 6:
                st.error("Esta fecha es **domingo**. Selecciona un día de lunes a viernes.")
            else:
                req_dates = [d_single]
                render_date_locks_preview(d_single)
        else:
            c1, c2 = st.columns(2)
            with c1:
                d_start = st.date_input("Desde", value=date.today() + timedelta(days=1), key="comp_d_from")
            with c2:
                d_end = st.date_input("Hasta", value=date.today() + timedelta(days=3), key="comp_d_to")
            req_dates = iter_dates_between(d_start, d_end, only_weekdays=True)
            if not req_dates:
                st.warning("El rango seleccionado no incluye días hábiles (Lunes a Viernes).")
            else:
                st.info(
                    f"Se solicitarán **{len(req_dates)} día(s) L-V**: "
                    + ", ".join(format_date_es(d) for d in req_dates)
                )
                for d in req_dates[:5]:
                    render_date_locks_preview(d)
                if len(req_dates) > 5:
                    st.caption(f"…y {len(req_dates) - 5} fecha(s) adicional(es) que también se validarán al enviar.")

    else:  # CATEGORY_DIA_SABADO
        sat_list = upcoming_saturdays(date.today(), count=20)
        sel_sats = st.multiselect(
            "Selecciona uno o varios sábados disponibles",
            options=sat_list,
            default=[],
            format_func=lambda d: format_date_es(d),
            key="comp_sat_multi",
        )
        otro_sab = st.checkbox("Elegir otro sábado manualmente", key="comp_sat_other_chk")
        if otro_sab:
            d_manual = st.date_input("Fecha sábado", value=sat_list[0], key="comp_sat_manual")
            if d_manual.weekday() != 5:
                st.error(f"La fecha {format_date_es(d_manual)} no es sábado.")
            elif d_manual not in sel_sats:
                sel_sats.append(d_manual)
        req_dates = sorted(set(sel_sats))
        for d in req_dates[:5]:
            render_date_locks_preview(d)
        if req_dates:
            st.caption(
                f"Total sábados seleccionados: **{len(req_dates)}** · Tu saldo disponible: **{avail:g} sábado(s)**"
            )

    notes = st.text_area("Motivo o nota (opcional)", placeholder="Ej. Cita médica, trámite personal...", max_chars=300)

    if st.button(
        "📨 Enviar solicitud y bloquear horario",
        type="primary",
        disabled=(avail <= 0 or not req_dates),
    ):
        try:
            ids = db.create_compensation_requests(
                employee_id=emp_id,
                category=category,
                req_dates=req_dates,
                start_time=start_time_sel,
                end_time=end_time_sel,
                notes=notes,
            )
            st.success(
                f"✅ Solicitud registrada (#{', #'.join(str(i) for i in ids)}). "
                "El horario quedó **bloqueado** en estado **Pendiente** hasta su aprobación o rechazo."
            )
            st.rerun()
        except db.DomainError as exc:
            st.error(f"⛔ {exc}")

    st.divider()
    st.markdown(f"### 📋 Solicitudes de {emp_map[emp_id]['full_name']}")
    my_reqs = db.list_compensation_requests(employee_id=emp_id)
    if not my_reqs:
        st.caption("Este empleado aún no tiene solicitudes de compensación.")
    else:
        rows = [
            {
                "ID": r["id"],
                "Fecha": format_date_es(r["req_date"]),
                "Apartado": db.CATEGORY_SHORT_LABELS[r["category"]],
                "Horario / Duración": (
                    f"{r['start_time']}–{r['end_time']} ({format_amount(r['amount'], r['category'])})"
                    if r["category"] == db.CATEGORY_HORAS
                    else "Día completo"
                ),
                "Estado": db.STATUS_LABELS[r["status"]],
                "Tu nota": r["notes"] or "-",
                "Nota autorización": r["decision_note"] or "-",
            }
            for r in reversed(my_reqs)
        ]
        st.dataframe(pd.DataFrame(rows), width="stretch", hide_index=True)


# ---------------------------------------------------------------------------
# PÁGINA 3: Registrar Tiempo Extra (protegido con usuario + contraseña)
# ---------------------------------------------------------------------------

def page_registrar_tiempo_extra() -> None:
    render_hero(
        "➕ Registrar Tiempo Extra Laborado",
        "Ingresa con usuario y contraseña autorizados para registrar o corregir horas y días extra.",
    )
    if not is_authorized():
        render_auth_box(
            "overtime",
            "Esta sección requiere usuario y contraseña autorizados para registrar horas/días extra.",
        )
        return

    active_emps = db.list_employees(include_inactive=False)
    if not active_emps:
        st.info("No hay empleados activos registrados. Agrega empleados en **⚙️ Empleados y Ajustes**.")
        return

    emp_map = {e["id"]: e for e in active_emps}

    with st.container(border=True):
        st.markdown("#### Nuevo registro de tiempo extra")
        col1, col2 = st.columns([1.4, 1.6])
        with col1:
            emp_id = st.selectbox(
                "Empleado",
                options=list(emp_map.keys()),
                format_func=lambda eid: (
                    f"{emp_map[eid]['full_name']} ({emp_map[eid]['department']})"
                    if emp_map[eid]["department"]
                    else emp_map[eid]["full_name"]
                ),
                key="ot_emp",
            )
        with col2:
            category = st.radio(
                "Apartado en que se acumulará",
                options=list(db.ALL_CATEGORIES),
                format_func=lambda c: {
                    db.CATEGORY_HORAS: "⏱️ Horas extra",
                    db.CATEGORY_DIA_REGULAR: "📅 Día entre semana (L-V)",
                    db.CATEGORY_DIA_SABADO: "🗓️ Día sábado",
                }[c],
                horizontal=True,
                key="ot_cat",
            )

        work_dates: list[date] = []
        amount_val: float | None = None
        start_time_val: str | None = None
        end_time_val: str | None = None

        if category == db.CATEGORY_HORAS:
            c_date, c_mode = st.columns([1, 1.5])
            with c_date:
                d_ot = st.date_input("Fecha en que hizo las horas extra", value=date.today(), key="ot_h_date")
            with c_mode:
                modo_h = st.radio(
                    "¿Cómo deseas ingresar las horas?",
                    ["Por horario (inicio y fin)", "Cantidad directa de horas"],
                    horizontal=True,
                    key="ot_h_mode",
                )
            work_dates = [d_ot]
            if modo_h == "Por horario (inicio y fin)":
                opts = time_slot_options("00:00", "23:30", 30)
                t1, t2 = st.columns(2)
                with t1:
                    start_time_val = st.selectbox("Hora inicio", opts, index=opts.index("17:00"), key="ot_h_start")
                with t2:
                    end_time_val = st.selectbox("Hora fin", opts, index=opts.index("19:00"), key="ot_h_end")
                try:
                    calc_h = db.hours_between(start_time_val, end_time_val)
                    st.caption(f"Total calculado: **{calc_h:g} h**")
                except db.DomainError as exc:
                    st.error(str(exc))
            else:
                amount_val = st.number_input(
                    "Cantidad de horas extra",
                    min_value=0.25,
                    max_value=24.0,
                    value=2.0,
                    step=0.25,
                    key="ot_h_amount",
                )
        elif category == db.CATEGORY_DIA_REGULAR:
            modo_d = st.radio("Fechas", ["Un día L-V", "Rango de días L-V"], horizontal=True, key="ot_d_mode")
            if modo_d == "Un día L-V":
                d_ot = st.date_input("Fecha laborada (Lunes a Viernes)", value=date.today(), key="ot_d_single")
                if d_ot.weekday() == 5:
                    st.warning("⚠️ Esa fecha es **sábado**. Cambia el apartado a **Día sábado**.")
                elif d_ot.weekday() == 6:
                    st.warning("⚠️ Esa fecha es **domingo**. Este apartado admite solo de lunes a viernes.")
                work_dates = [d_ot]
            else:
                cd1, cd2 = st.columns(2)
                with cd1:
                    d_from = st.date_input("Desde", value=date.today(), key="ot_d_from")
                with cd2:
                    d_to = st.date_input("Hasta", value=date.today() + timedelta(days=1), key="ot_d_to")
                work_dates = iter_dates_between(d_from, d_to, only_weekdays=True)
                st.caption(
                    f"Días L-V detectados ({len(work_dates)}): "
                    + (", ".join(format_date_es(d) for d in work_dates) if work_dates else "ninguno")
                )
        else:
            sats_recent = sorted(
                set(upcoming_saturdays(date.today() - timedelta(weeks=8), count=14)),
                reverse=True,
            )
            sel_sats = st.multiselect(
                "Selecciona el/los sábado(s) laborados",
                options=sats_recent,
                format_func=lambda d: format_date_es(d),
                key="ot_sat_multi",
            )
            otro_sat = st.checkbox("Ingresar otra fecha de sábado", key="ot_sat_other")
            if otro_sat:
                d_man = st.date_input("Fecha sábado", value=sats_recent[0], key="ot_sat_man")
                if d_man.weekday() != 5:
                    st.error(f"{format_date_es(d_man)} no es sábado.")
                elif d_man not in sel_sats:
                    sel_sats.append(d_man)
            work_dates = sorted(set(sel_sats))

        reason = st.text_input(
            "Motivo / actividad realizada (opcional)",
            placeholder="Ej. Cierre de mes, inventario, apoyo extraordinario...",
            key="ot_reason",
        )

        if st.button("💾 Guardar tiempo extra", type="primary"):
            try:
                created = db.register_overtime_entries(
                    employee_id=emp_id,
                    category=category,
                    work_dates=work_dates,
                    amount=amount_val,
                    start_time=start_time_val,
                    end_time=end_time_val,
                    reason=reason,
                    recorded_by=current_actor(),
                )
                st.success(
                    f"✅ Se guardó correctamente ({len(created)} registro(s)) en "
                    f"**{db.CATEGORY_LABELS[category]}** para **{emp_map[emp_id]['full_name']}**."
                )
                st.rerun()
            except db.DomainError as exc:
                st.error(f"⛔ {exc}")

    st.divider()
    st.markdown("### 🧾 Registros recientes de tiempo extra")
    col_f1, col_f2 = st.columns([1.4, 1.2])
    with col_f1:
        f_emp = st.selectbox(
            "Filtrar por empleado",
            options=[None] + list(emp_map.keys()),
            format_func=lambda x: "Todos los empleados" if x is None else emp_map[x]["full_name"],
            key="ot_hist_emp",
        )
    with col_f2:
        f_cat = st.selectbox(
            "Filtrar por apartado",
            options=[None] + list(db.ALL_CATEGORIES),
            format_func=lambda x: "Todos los apartados" if x is None else db.CATEGORY_LABELS[x],
            key="ot_hist_cat",
        )

    entries = db.list_overtime_entries(employee_id=f_emp, category=f_cat)
    if not entries:
        st.info("No hay registros de tiempo extra que coincidan con el filtro.")
        return

    rows = [
        {
            "ID": e["id"],
            "Fecha": format_date_es(e["work_date"]),
            "Empleado": e["employee_name"],
            "Apartado": db.CATEGORY_SHORT_LABELS[e["category"]],
            "Horario": f"{e['start_time']}–{e['end_time']}" if e["start_time"] and e["end_time"] else "-",
            "Cantidad": format_amount(e["amount"], e["category"]),
            "Motivo": e["reason"] or "-",
            "Registrado por": e["recorded_by"],
        }
        for e in entries
    ]
    st.dataframe(pd.DataFrame(rows), width="stretch", hide_index=True)

    with st.expander("🗑️ Eliminar un registro erróneo (con confirmación)"):
        entry_options = {e["id"]: e for e in entries[:100]}
        del_id = st.selectbox(
            "Selecciona el registro a eliminar",
            options=list(entry_options.keys()),
            format_func=lambda i: (
                f"#{i} | {entry_options[i]['employee_name']} | {entry_options[i]['work_date']} | "
                f"{db.CATEGORY_SHORT_LABELS[entry_options[i]['category']]} | "
                f"{format_amount(entry_options[i]['amount'], entry_options[i]['category'])}"
            ),
            key="ot_del_id",
        )
        confirm_del = st.checkbox(
            "Confirmo que deseo eliminar este registro de tiempo extra.",
            key="ot_del_chk",
        )
        if st.button("Eliminar registro seleccionado", disabled=not confirm_del, key="ot_del_btn"):
            try:
                db.delete_overtime_entry(del_id, actor=current_actor())
                st.success(f"Registro #{del_id} eliminado correctamente.")
                st.rerun()
            except db.DomainError as exc:
                st.error(f"⛔ {exc}")


# ---------------------------------------------------------------------------
# PÁGINA 4: Solicitudes y Bloqueos (lectura libre; aprobar/rechazar con clave)
# ---------------------------------------------------------------------------

def page_solicitudes_bloqueos() -> None:
    render_hero(
        "✅ Solicitudes y Horarios Bloqueados",
        "Consulta todos los bloqueos vigentes. Para aprobar, rechazar o cancelar solicitudes es necesario iniciar sesión.",
    )

    all_reqs = db.list_compensation_requests()
    all_emps = db.list_employees(include_inactive=True)
    balances_all = db.get_all_employee_balances(include_inactive=True)
    ot_all = db.list_overtime_entries()

    excel_bytes = generate_excel_report(balances_all, ot_all, all_reqs, all_emps, org_name=ORG_NAME)
    st.download_button(
        "📥 Exportar reporte completo a Excel (.xlsx)",
        data=excel_bytes,
        file_name=f"control_horas_extra_{date.today().isoformat()}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

    if not is_authorized():
        with st.expander("🔐 Iniciar sesión para aprobar / rechazar solicitudes"):
            render_auth_box(
                "approval",
                "Ingresa con tu usuario y contraseña autorizados para habilitar los botones de aprobación.",
            )

    flash = st.session_state.pop("approval_mail_flash", None)
    if flash is not None:
        ok_mail, msg_mail = flash
        if ok_mail:
            st.success(f"Solicitud aprobada. {msg_mail}")
        else:
            st.warning(f"Solicitud aprobada, pero no se pudo enviar el correo: {msg_mail}")

    pending = [r for r in all_reqs if r["status"] == db.STATUS_PENDIENTE]
    st.markdown(f"### ⏳ Solicitudes pendientes ({len(pending)})")

    if not pending:
        st.success("No hay solicitudes pendientes por revisar.")
    else:
        for r in pending:
            rango = (
                f"{r['start_time']} – {r['end_time']} ({format_amount(r['amount'], r['category'])})"
                if r["category"] == db.CATEGORY_HORAS
                else "Día completo"
            )
            with st.container(border=True):
                c_info, c_act = st.columns([2.2, 1.5])
                with c_info:
                    st.markdown(
                        f"{_status_badge_html(r['status'])} {_cat_badge_html(r['category'])} "
                        f"**#{r['id']} · {r['employee_name']}**",
                        unsafe_allow_html=True,
                    )
                    st.markdown(
                        f"📅 **{format_date_es(r['req_date'])}** · **{rango}**"
                        + (f"  \n📝 *Nota empleado:* {r['notes']}" if r["notes"] else "")
                    )
                    st.caption(f"Solicitado el: {r['created_at'].replace('T', ' ')}")
                with c_act:
                    if is_authorized():
                        note_dec = st.text_input(
                            "Nota / observación",
                            key=f"dec_note_{r['id']}",
                            placeholder="Opcional",
                        )
                        b1, b2 = st.columns(2)
                        with b1:
                            if st.button("✅ Aprobar", key=f"appr_{r['id']}", type="primary", width="stretch"):
                                try:
                                    db.decide_compensation_request(
                                        r["id"], db.STATUS_APROBADO, actor=current_actor(), decision_note=note_dec
                                    )
                                    ok_mail, msg_mail = email_service.notify_compensation_approved(r["id"])
                                    st.session_state["approval_mail_flash"] = (ok_mail, msg_mail)
                                    st.rerun()
                                except db.DomainError as exc:
                                    st.error(str(exc))
                        with b2:
                            if st.button("✖ Rechazar", key=f"rej_{r['id']}", width="stretch"):
                                try:
                                    db.decide_compensation_request(
                                        r["id"], db.STATUS_RECHAZADO, actor=current_actor(), decision_note=note_dec
                                    )
                                    st.info("Solicitud rechazada. El horario quedó liberado.")
                                    st.rerun()
                                except db.DomainError as exc:
                                    st.error(str(exc))
                    else:
                        st.caption("🔒 Horario bloqueado (inicia sesión arriba para aprobar o rechazar).")

    st.divider()
    st.markdown("### 🔒 Bloqueos aprobados vigentes y futuros")
    approved_future = [
        r
        for r in all_reqs
        if r["status"] == db.STATUS_APROBADO and r["req_date"] >= date.today().isoformat()
    ]
    if not approved_future:
        st.caption("No hay compensaciones aprobadas futuras.")
    else:
        for r in approved_future:
            rango = (
                f"{r['start_time']} – {r['end_time']} ({format_amount(r['amount'], r['category'])})"
                if r["category"] == db.CATEGORY_HORAS
                else "Día completo"
            )
            with st.container(border=True):
                c1, c2 = st.columns([2.5, 1.2])
                with c1:
                    st.markdown(
                        f"{_status_badge_html(r['status'])} {_cat_badge_html(r['category'])} "
                        f"**#{r['id']} · {r['employee_name']}** — {format_date_es(r['req_date'])} ({rango})",
                        unsafe_allow_html=True,
                    )
                    if r["decision_note"]:
                        st.caption(f"Nota autorización: {r['decision_note']}")
                with c2:
                    if is_authorized():
                        with st.popover("Cancelar y liberar"):
                            c_note = st.text_input("Motivo de cancelación", key=f"can_note_{r['id']}")
                            chk_c = st.checkbox("Confirmar liberación de horario", key=f"can_chk_{r['id']}")
                            if st.button("Confirmar cancelación", key=f"can_btn_{r['id']}", disabled=not chk_c, type="primary"):
                                try:
                                    db.decide_compensation_request(
                                        r["id"], db.STATUS_CANCELADO, actor=current_actor(), decision_note=c_note
                                    )
                                    st.success("Compensación cancelada y horario liberado.")
                                    st.rerun()
                                except db.DomainError as exc:
                                    st.error(str(exc))

    st.divider()
    st.markdown("### 📚 Historial completo de solicitudes")
    f_status = st.multiselect(
        "Filtrar por estado",
        options=list(db.STATUS_LABELS.keys()),
        default=list(db.STATUS_LABELS.keys()),
        format_func=lambda s: db.STATUS_LABELS[s],
    )
    hist_filtered = [r for r in all_reqs if r["status"] in f_status]
    if not hist_filtered:
        st.caption("No hay registros para los estados seleccionados.")
    else:
        hist_rows = [
            {
                "ID": r["id"],
                "Fecha": format_date_es(r["req_date"]),
                "Empleado": r["employee_name"],
                "Apartado": db.CATEGORY_SHORT_LABELS[r["category"]],
                "Horario": f"{r['start_time']}–{r['end_time']}" if r["start_time"] and r["end_time"] else "Día completo",
                "Cantidad": format_amount(r["amount"], r["category"]),
                "Estado": db.STATUS_LABELS[r["status"]],
                "Revisado por": r["decided_by"] or "-",
                "Nota decisión": r["decision_note"] or "-",
            }
            for r in reversed(hist_filtered)
        ]
        st.dataframe(pd.DataFrame(hist_rows), width="stretch", hide_index=True)


# ---------------------------------------------------------------------------
# PÁGINA 5: Empleados y Ajustes
# ---------------------------------------------------------------------------

def page_empleados_ajustes() -> None:
    render_hero(
        "⚙️ Empleados y Ajustes",
        "Administra la lista de empleados (agregar, editar o retirar con doble confirmación) y los ajustes generales.",
    )

    tab_emps, tab_sec, tab_audit = st.tabs(
        ["👥 Gestión de Empleados", "⚙️ Horarios y Contraseña", "📜 Auditoría y Respaldo"]
    )

    with tab_emps:
        DEPARTMENT_OPTIONS = ["Departamento de Repuestos"]
        ROLE_OPTIONS = ["Almacenero", "Asesor", "Administrativo"]

        if st.session_state.pop("reset_add_emp_fields", False):
            st.session_state["add_emp_first"] = ""
            st.session_state["add_emp_last"] = ""
            st.session_state["add_emp_email"] = ""
            st.session_state["add_emp_last_auto_email"] = ""

        st.markdown("#### ➕ Agregar nuevo empleado")
        with st.container(border=True):
            c1, c2 = st.columns(2)
            with c1:
                new_first = st.text_input("Nombre(s) *", placeholder="Ej. Rodrigo", key="add_emp_first")
            with c2:
                new_last = st.text_input("Apellidos *", placeholder="Ej. Fuentes Cornejo", key="add_emp_last")

            auto_email = db.generate_corporate_email(new_first, new_last)
            prev_auto = st.session_state.get("add_emp_last_auto_email", "")
            cur_email = st.session_state.get("add_emp_email", "")
            if not cur_email or cur_email == prev_auto:
                st.session_state["add_emp_email"] = auto_email
            st.session_state["add_emp_last_auto_email"] = auto_email

            c3, c4, c5 = st.columns([1.4, 1.2, 1.0])
            with c3:
                new_email = st.text_input(
                    "Correo electrónico (editable)",
                    placeholder="Ej. rfuentes@mitsuiautomotriz.com",
                    key="add_emp_email",
                )
            with c4:
                new_dept = st.selectbox("Área / Departamento", options=DEPARTMENT_OPTIONS, key="add_emp_dept")
            with c5:
                new_role = st.selectbox("Cargo", options=ROLE_OPTIONS, key="add_emp_role")

            if st.button("Agregar empleado", type="primary", key="add_emp_submit"):
                try:
                    db.add_employee(
                        department=new_dept,
                        role_title=new_role,
                        actor=current_actor(),
                        first_name=new_first,
                        last_name=new_last,
                        email=new_email,
                    )
                    st.session_state["reset_add_emp_fields"] = True
                    st.success(f"✅ Empleado '{new_first.strip()} {new_last.strip()}' agregado correctamente.")
                    st.rerun()
                except db.DomainError as exc:
                    st.error(str(exc))

        st.divider()
        active_bal = db.get_all_employee_balances(include_inactive=False)
        st.markdown(f"#### ✅ Empleados activos ({len(active_bal)})")
        if not active_bal:
            st.info("No hay empleados activos registrados todavía.")
        else:
            for b in active_bal:
                eid = b["employee_id"]
                with st.container(border=True):
                    c_info, c_bal, c_actions = st.columns([1.7, 1.8, 1.1])
                    with c_info:
                        st.markdown(f"**{b['full_name']}**")
                        meta = " · ".join(x for x in [b["department"], b["role_title"]] if x)
                        st.caption(meta or "Sin área/cargo asignado")
                        if b.get("email"):
                            st.caption(f"📧 {b['email']}")
                    with c_bal:
                        st.markdown(
                            f"⏱️ **{b['horas_available']:g} h** &nbsp;|&nbsp; "
                            f"📅 **{b['dia_regular_available']:g} d** &nbsp;|&nbsp; "
                            f"🟣 **{b['dia_sabado_available']:g} sáb**"
                        )
                        if b["horas_pending"] or b["dia_regular_pending"] or b["dia_sabado_pending"]:
                            st.caption("Tiene solicitudes pendientes.")
                    with c_actions:
                        if st.button("🚫 Retirar", key=f"ret_{eid}", width="stretch"):
                            dialog_deactivate_employee(eid)

                    with st.expander("✏️ Editar datos"):
                        with st.form(f"edit_emp_{eid}"):
                            ec_n1, ec_n2 = st.columns(2)
                            with ec_n1:
                                e_first = st.text_input(
                                    "Nombre(s)",
                                    value=b.get("first_name") or b["full_name"].split(maxsplit=1)[0],
                                    key=f"ef_{eid}",
                                )
                            with ec_n2:
                                fallback_last = (
                                    b["full_name"].split(maxsplit=1)[1]
                                    if len(b["full_name"].split(maxsplit=1)) > 1
                                    else ""
                                )
                                e_last = st.text_input(
                                    "Apellidos",
                                    value=b.get("last_name") or fallback_last,
                                    key=f"el_{eid}",
                                )

                            ec1, ec2, ec3 = st.columns([1.5, 1.2, 1.0])
                            with ec1:
                                e_email = st.text_input(
                                    "Correo electrónico",
                                    value=b.get("email") or db.generate_corporate_email(e_first, e_last),
                                    key=f"em_{eid}",
                                )
                            with ec2:
                                dept_idx = (
                                    DEPARTMENT_OPTIONS.index(b["department"])
                                    if b["department"] in DEPARTMENT_OPTIONS
                                    else 0
                                )
                                e_dept = st.selectbox(
                                    "Área / Departamento",
                                    options=DEPARTMENT_OPTIONS,
                                    index=dept_idx,
                                    key=f"ed_{eid}",
                                )
                            with ec3:
                                role_idx = (
                                    ROLE_OPTIONS.index(b["role_title"])
                                    if b["role_title"] in ROLE_OPTIONS
                                    else 0
                                )
                                e_role = st.selectbox(
                                    "Cargo",
                                    options=ROLE_OPTIONS,
                                    index=role_idx,
                                    key=f"er_{eid}",
                                )
                            if st.form_submit_button("Guardar cambios"):
                                try:
                                    db.update_employee(
                                        eid,
                                        department=e_dept,
                                        role_title=e_role,
                                        actor=current_actor(),
                                        first_name=e_first,
                                        last_name=e_last,
                                        email=e_email,
                                    )
                                    st.success("Datos actualizados.")
                                    st.rerun()
                                except db.DomainError as exc:
                                    st.error(str(exc))

        all_emps = db.list_employees(include_inactive=True)
        inactive_emps = [e for e in all_emps if e["active"] == 0]
        if inactive_emps:
            st.divider()
            with st.expander(f"🗂️ Empleados retirados / inactivos ({len(inactive_emps)})"):
                for e in inactive_emps:
                    eid = e["id"]
                    summary = db.get_employee_summary_for_removal(eid)
                    c1, c2, c3 = st.columns([2, 1, 1.2])
                    with c1:
                        st.markdown(f"**{e['full_name']}**")
                        st.caption(
                            f"Retirado el: {(e['deactivated_at'] or '-').replace('T', ' ')} · "
                            f"Historial: {summary['overtime_count']} extra / {summary['request_count']} sol."
                        )
                    with c2:
                        if st.button("🔄 Reactivar", key=f"react_{eid}", width="stretch"):
                            dialog_reactivate_employee(eid)
                    with c3:
                        if summary["can_delete_permanently"]:
                            if st.button("🗑️ Eliminar", key=f"delp_{eid}", width="stretch"):
                                dialog_delete_employee_perm(eid)
                        else:
                            st.caption("Con historial protegido")

    with tab_sec:
        st.markdown("#### 🏢 Datos y horario laboral de referencia")
        time_opts = time_slot_options("05:00", "23:00", 30)
        with st.form("settings_form"):
            org_in = st.text_input("Nombre de la empresa / área", value=cfg.get("org_name", "Control de Horas Extra"))
            c1, c2, c3, c4 = st.columns(4)
            with c1:
                ws_def = cfg.get("work_start_hour", "08:00")
                ws = st.selectbox("Inicio L-V", time_opts, index=time_opts.index(ws_def) if ws_def in time_opts else 6)
            with c2:
                we_def = cfg.get("work_end_hour", "17:00")
                we = st.selectbox("Fin L-V", time_opts, index=time_opts.index(we_def) if we_def in time_opts else 24)
            with c3:
                ss_def = cfg.get("sat_start_hour", "08:00")
                ss = st.selectbox("Inicio sábado", time_opts, index=time_opts.index(ss_def) if ss_def in time_opts else 6)
            with c4:
                se_def = cfg.get("sat_end_hour", "13:00")
                se = st.selectbox("Fin sábado", time_opts, index=time_opts.index(se_def) if se_def in time_opts else 16)
            if st.form_submit_button("Guardar ajustes", type="primary"):
                try:
                    db.update_settings(org_in, ws, we, ss, se, actor=current_actor())
                    st.success("✅ Ajustes actualizados.")
                    st.rerun()
                except db.DomainError as exc:
                    st.error(str(exc))

        st.divider()
        st.markdown("#### 📧 Notificaciones por correo al aprobar")
        st.caption(
            "Al aprobar horas o días en compensación se envía un correo automático a los destinatarios principales. "
            "Cuando solicita un **Almacenero**, se copia automáticamente (`CC`) a todos los almaceneros activos."
        )
        email_enabled_cur = cfg.get("email_enabled", "1") == "1"
        email_mode_cur = cfg.get("email_mode", "outlook")
        mode_options = ["outlook", "smtp"]
        mode_labels = {
            "outlook": "Outlook de escritorio (Windows, automático sin contraseña)",
            "smtp": "Servidor SMTP (Microsoft 365 / Gmail / otro)",
        }

        em_enabled = st.checkbox(
            "Enviar correo automáticamente al aprobar solicitudes",
            value=email_enabled_cur,
            key="cfg_email_enabled",
        )
        em_to = st.text_input(
            "Destinatarios principales (Para / To, separados por coma)",
            value=cfg.get("email_to", "lcruz@mitsuiautomotriz.com, lvelasco@mitsuiautomotriz.com"),
            key="cfg_email_to",
        )
        em_mode = st.selectbox(
            "Método de envío",
            options=mode_options,
            index=mode_options.index(email_mode_cur) if email_mode_cur in mode_options else 0,
            format_func=lambda m: mode_labels[m],
            key="cfg_email_mode",
        )

        if em_mode == "smtp":
            c_sh, c_sp, c_st = st.columns([2.2, 1, 1])
            with c_sh:
                em_host = st.text_input(
                    "Servidor SMTP",
                    value=cfg.get("smtp_host", "smtp.office365.com"),
                    key="cfg_smtp_host",
                )
            with c_sp:
                em_port = st.number_input(
                    "Puerto",
                    min_value=1,
                    max_value=65535,
                    value=int(cfg.get("smtp_port", "587") or 587),
                    step=1,
                    key="cfg_smtp_port",
                )
            with c_st:
                st.write("")
                st.write("")
                em_tls = st.checkbox(
                    "STARTTLS",
                    value=cfg.get("smtp_use_tls", "1") == "1",
                    key="cfg_smtp_tls",
                )
            c_su, c_spw = st.columns(2)
            with c_su:
                em_user = st.text_input(
                    "Correo remitente",
                    value=cfg.get("smtp_user", ""),
                    placeholder="tu_correo@mitsuiautomotriz.com",
                    key="cfg_smtp_user",
                )
            with c_spw:
                em_pass = st.text_input(
                    "Contraseña / Contraseña de aplicación",
                    value=cfg.get("smtp_password", ""),
                    type="password",
                    key="cfg_smtp_pass",
                )
        else:
            em_host = cfg.get("smtp_host", "smtp.office365.com")
            em_port = int(cfg.get("smtp_port", "587") or 587)
            em_tls = cfg.get("smtp_use_tls", "1") == "1"
            em_user = cfg.get("smtp_user", "")
            em_pass = cfg.get("smtp_password", "")

        if st.button("Guardar configuración de correo", type="primary", key="save_email_cfg"):
            try:
                db.update_email_settings(
                    email_enabled=em_enabled,
                    email_mode=em_mode,
                    email_to=em_to,
                    smtp_host=em_host,
                    smtp_port=int(em_port),
                    smtp_user=em_user,
                    smtp_password=em_pass,
                    smtp_use_tls=em_tls,
                    actor=current_actor(),
                )
                st.success("✅ Configuración de correo guardada.")
                st.rerun()
            except db.DomainError as exc:
                st.error(str(exc))

        with st.expander("🧪 Probar envío de correo"):
            test_target = st.text_input(
                "Enviar correo de prueba a",
                value=em_user or "",
                placeholder="ejemplo@mitsuiautomotriz.com",
                key="test_email_target",
            )
            if st.button("Enviar prueba ahora", key="btn_test_email"):
                test_cfg = {
                    **cfg,
                    "email_enabled": "1",
                    "email_mode": em_mode,
                    "email_to": em_to,
                    "smtp_host": em_host,
                    "smtp_port": str(int(em_port)),
                    "smtp_user": em_user,
                    "smtp_password": em_pass,
                    "smtp_use_tls": "1" if em_tls else "0",
                }
                ok_t, msg_t = email_service.send_test_email(test_cfg, test_target)
                if ok_t:
                    st.success(f"✅ {msg_t}")
                else:
                    st.error(msg_t)

        st.divider()
        st.markdown("#### 🔐 Cambiar usuario y contraseña de registro / aprobación")
        st.caption(
            "Estas credenciales se usan exclusivamente para **registrar tiempo extra** y **aprobar/rechazar solicitudes**."
        )
        with st.form("chg_creds_form", clear_on_submit=True):
            cur_u = st.text_input("Usuario actual", placeholder="rfuentes")
            cur_p = st.text_input("Contraseña actual", type="password")
            c_u, c_p1, c_p2 = st.columns(3)
            with c_u:
                new_u = st.text_input("Nuevo usuario", value=cfg.get("auth_username", db.DEFAULT_AUTH_USERNAME))
            with c_p1:
                new_p1 = st.text_input("Nueva contraseña", type="password")
            with c_p2:
                new_p2 = st.text_input("Confirmar nueva contraseña", type="password")
            if st.form_submit_button("Actualizar credenciales"):
                if not db.verify_credentials(cur_u, cur_p):
                    st.error("El usuario o la contraseña actual no son correctos.")
                elif new_p1 != new_p2:
                    st.error("Las nuevas contraseñas no coinciden.")
                else:
                    try:
                        db.update_credentials(new_u, new_p1, actor=cur_u.strip())
                        if st.session_state.auth_user:
                            st.session_state.auth_user = new_u.strip()
                        st.success("✅ Usuario y contraseña actualizados.")
                    except db.DomainError as exc:
                        st.error(str(exc))

    with tab_audit:
        st.markdown("#### 💾 Respaldo de base de datos")
        backup_bytes = db.read_db_backup_bytes()
        st.download_button(
            "⬇️ Descargar copia de seguridad (.db)",
            data=backup_bytes,
            file_name=f"respaldo_horas_extra_{datetime.now().strftime('%Y%m%d_%H%M')}.db",
            mime="application/octet-stream",
        )
        st.divider()
        st.markdown("#### 📜 Registro de auditoría (últimas 100 acciones)")
        logs = db.list_audit_log(limit=100)
        if not logs:
            st.caption("Aún no hay eventos registrados.")
        else:
            st.dataframe(
                pd.DataFrame(
                    [
                        {
                            "Fecha/Hora": lg["created_at"].replace("T", " "),
                            "Responsable": lg["actor"],
                            "Acción": lg["action"],
                            "Detalle": lg["details"],
                        }
                        for lg in logs
                    ]
                ),
                width="stretch",
                hide_index=True,
            )


# ---------------------------------------------------------------------------
# Enrutamiento de páginas
# ---------------------------------------------------------------------------

if selected_page == PAGES[0]:
    page_saldos_calendario()
elif selected_page == PAGES[1]:
    page_solicitar_compensacion()
elif selected_page == PAGES[2]:
    page_registrar_tiempo_extra()
elif selected_page == PAGES[3]:
    page_solicitudes_bloqueos()
elif selected_page == PAGES[4]:
    page_empleados_ajustes()
