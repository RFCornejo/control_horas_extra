"""Utilidades de formato en español, calendario mensual visual y exportación a Excel."""

from __future__ import annotations

import calendar
import html
import io
from datetime import date, timedelta
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from db import (
    CATEGORY_DIA_REGULAR,
    CATEGORY_DIA_SABADO,
    CATEGORY_HORAS,
    CATEGORY_LABELS,
    CATEGORY_SHORT_LABELS,
    STATUS_APROBADO,
    STATUS_LABELS,
    STATUS_PENDIENTE,
)

MONTH_NAMES_ES = [
    "",
    "Enero",
    "Febrero",
    "Marzo",
    "Abril",
    "Mayo",
    "Junio",
    "Julio",
    "Agosto",
    "Septiembre",
    "Octubre",
    "Noviembre",
    "Diciembre",
]

WEEKDAYS_SHORT_ES = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
WEEKDAYS_FULL_ES = [
    "Lunes",
    "Martes",
    "Miércoles",
    "Jueves",
    "Viernes",
    "Sábado",
    "Domingo",
]


def format_date_es(d: date | str) -> str:
    if isinstance(d, str):
        d = date.fromisoformat(d)
    return f"{WEEKDAYS_SHORT_ES[d.weekday()]} {d.day:02d}/{d.month:02d}/{d.year}"


def format_amount(value: float, category: str) -> str:
    v = round(float(value), 2)
    text = f"{int(v)}" if abs(v - int(v)) < 1e-9 else f"{v:g}"
    if category == CATEGORY_HORAS:
        return f"{text} h"
    if abs(v - 1.0) < 1e-9:
        return "1 día"
    return f"{text} días"


def iter_dates_between(start_d: date, end_d: date, *, only_weekdays: bool = False, only_saturdays: bool = False) -> list[date]:
    if end_d < start_d:
        return []
    result: list[date] = []
    cur = start_d
    while cur <= end_d:
        if only_weekdays and cur.weekday() >= 5:
            pass
        elif only_saturdays and cur.weekday() != 5:
            pass
        else:
            result.append(cur)
        cur += timedelta(days=1)
    return result


def upcoming_saturdays(from_date: date | None = None, count: int = 16) -> list[date]:
    start = from_date or date.today()
    days_ahead = (5 - start.weekday()) % 7
    first_sat = start + timedelta(days=days_ahead)
    return [first_sat + timedelta(weeks=i) for i in range(count)]


def time_slot_options(start_hhmm: str = "06:00", end_hhmm: str = "22:00", step_minutes: int = 30) -> list[str]:
    sh, sm = (int(x) for x in start_hhmm.split(":")[:2])
    eh, em = (int(x) for x in end_hhmm.split(":")[:2])
    cur = sh * 60 + sm
    end_m = eh * 60 + em
    opts: list[str] = []
    while cur <= end_m:
        opts.append(f"{cur // 60:02d}:{cur % 60:02d}")
        cur += step_minutes
    return opts


def _first_name_label(full_name: str) -> str:
    parts = full_name.strip().split()
    if len(parts) <= 1:
        return full_name
    return f"{parts[0]} {parts[1][0]}."


def build_month_calendar_html(
    year: int,
    month: int,
    blocks: list[dict[str, Any]],
    *,
    highlight_today: date | None = None,
) -> str:
    """Genera un calendario mensual HTML moderno con todos los horarios/días bloqueados."""
    today = highlight_today or date.today()
    blocks_by_date: dict[str, list[dict[str, Any]]] = {}
    for b in blocks:
        blocks_by_date.setdefault(b["req_date"], []).append(b)

    cal = calendar.Calendar(firstweekday=0)  # Lunes
    weeks = cal.monthdatescalendar(year, month)

    header_cells = "".join(
        f'<div class="cal-dow{" cal-weekend-hdr" if idx >= 5 else ""}">{label}</div>'
        for idx, label in enumerate(WEEKDAYS_SHORT_ES)
    )

    body_rows: list[str] = []
    for week in weeks:
        cells: list[str] = []
        for d in week:
            in_month = d.month == month
            is_today = d == today
            is_sat = d.weekday() == 5
            is_sun = d.weekday() == 6

            classes = ["cal-cell"]
            if not in_month:
                classes.append("cal-outside")
            if is_today:
                classes.append("cal-today")
            if is_sun:
                classes.append("cal-sun")
            elif is_sat:
                classes.append("cal-sat")

            day_blocks = blocks_by_date.get(d.isoformat(), [])
            has_full_day = any(b["category"] in (CATEGORY_DIA_REGULAR, CATEGORY_DIA_SABADO) for b in day_blocks)
            if has_full_day and in_month:
                classes.append("cal-full-blocked")

            chips_html: list[str] = []
            for b in day_blocks:
                emp_short = html.escape(_first_name_label(b["employee_name"]))
                emp_full = html.escape(b["employee_name"])
                status = b["status"]
                cat = b["category"]
                if cat == CATEGORY_HORAS:
                    time_txt = f"{b['start_time']}-{b['end_time']}"
                    cat_cls = "chip-horas"
                elif cat == CATEGORY_DIA_SABADO:
                    time_txt = "Sábado completo"
                    cat_cls = "chip-sabado"
                else:
                    time_txt = "Día completo"
                    cat_cls = "chip-dia"

                status_cls = "chip-aprobado" if status == STATUS_APROBADO else "chip-pendiente"
                status_icon = "🔒" if status == STATUS_APROBADO else "⏳"
                tooltip = (
                    f"{emp_full} | {CATEGORY_LABELS.get(cat, cat)} | {time_txt} | "
                    f"Estado: {STATUS_LABELS.get(status, status)}"
                )
                chips_html.append(
                    f'<div class="cal-chip {cat_cls} {status_cls}" title="{html.escape(tooltip)}">'
                    f'<span class="cal-chip-top">{status_icon} {emp_short}</span>'
                    f'<span class="cal-chip-time">{html.escape(time_txt)}</span>'
                    f"</div>"
                )

            day_badge = f'<span class="cal-day-num">{d.day}</span>'
            if is_sat and in_month:
                day_badge += '<span class="cal-sat-tag">SÁB</span>'

            cells.append(
                f'<div class="{" ".join(classes)}">'
                f'<div class="cal-day-hdr">{day_badge}</div>'
                f'<div class="cal-chips">{"".join(chips_html)}</div>'
                f"</div>"
            )
        body_rows.append("".join(cells))

    grid_html = (
        '<div class="cal-wrapper">'
        f'<div class="cal-grid">{header_cells}{"".join(body_rows)}</div>'
        "</div>"
    )
    return grid_html


def generate_excel_report(
    balances: list[dict[str, Any]],
    overtime_entries: list[dict[str, Any]],
    comp_requests: list[dict[str, Any]],
    employees: list[dict[str, Any]],
    org_name: str = "Control de Horas Extra",
) -> bytes:
    """Genera un archivo Excel (.xlsx) profesional con 4 hojas de control."""
    wb = Workbook()

    header_fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True, size=11)
    title_font = Font(color="0F172A", bold=True, size=14)
    thin = Side(border_style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    zebra_fill = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    def _style_sheet(ws, title: str, headers: list[str], rows: list[list[Any]]) -> None:
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        t_cell = ws.cell(row=1, column=1, value=f"{org_name} — {title}")
        t_cell.font = title_font
        t_cell.alignment = Alignment(vertical="center")
        ws.row_dimensions[1].height = 28

        for col_idx, h in enumerate(headers, start=1):
            c = ws.cell(row=3, column=col_idx, value=h)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = border
        ws.row_dimensions[3].height = 26

        for r_idx, row_vals in enumerate(rows, start=4):
            use_zebra = (r_idx % 2 == 1)
            for c_idx, val in enumerate(row_vals, start=1):
                c = ws.cell(row=r_idx, column=c_idx, value=val)
                c.border = border
                c.alignment = Alignment(vertical="center", wrap_text=True)
                if use_zebra:
                    c.fill = zebra_fill

        ws.auto_filter.ref = f"A3:{get_column_letter(len(headers))}{max(3, 3 + len(rows))}"
        ws.freeze_panes = "A4"

        for col_idx in range(1, len(headers) + 1):
            max_len = len(str(headers[col_idx - 1]))
            for r_idx in range(4, 4 + len(rows)):
                val = ws.cell(row=r_idx, column=col_idx).value
                if val is not None:
                    max_len = max(max_len, len(str(val)))
            ws.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 3, 12), 42)

    # Hoja 1: Saldos
    ws1 = wb.active
    ws1.title = "Saldos"
    s_headers = [
        "Empleado",
        "Área / Depto.",
        "Estado",
        "Horas ganadas",
        "Horas comprometidas",
        "Horas disponibles",
        "Días L-V ganados",
        "Días L-V comprometidos",
        "Días L-V disponibles",
        "Sábados ganados",
        "Sábados comprometidos",
        "Sábados disponibles",
    ]
    s_rows = [
        [
            b["full_name"],
            b["department"] or "-",
            "Activo" if b["active"] else "Retirado",
            b["horas_earned"],
            b["horas_committed"],
            b["horas_available"],
            b["dia_regular_earned"],
            b["dia_regular_committed"],
            b["dia_regular_available"],
            b["dia_sabado_earned"],
            b["dia_sabado_committed"],
            b["dia_sabado_available"],
        ]
        for b in balances
    ]
    _style_sheet(ws1, "Resumen de Saldos por Apartado", s_headers, s_rows)

    # Hoja 2: Tiempo extra
    ws2 = wb.create_sheet("Tiempo_Extra")
    o_headers = [
        "ID",
        "Empleado",
        "Área",
        "Apartado",
        "Fecha laborada",
        "Hora inicio",
        "Hora fin",
        "Cantidad",
        "Observación",
        "Registrado por",
        "Fecha registro",
    ]
    o_rows = [
        [
            o["id"],
            o["employee_name"],
            o["department"] or "-",
            CATEGORY_LABELS.get(o["category"], o["category"]),
            o["work_date"],
            o["start_time"] or "-",
            o["end_time"] or "-",
            o["amount"],
            o["reason"] or "",
            o["recorded_by"],
            o["created_at"],
        ]
        for o in overtime_entries
    ]
    _style_sheet(ws2, "Registro de Tiempo Extra Laborado", o_headers, o_rows)

    # Hoja 3: Compensaciones
    ws3 = wb.create_sheet("Compensaciones")
    c_headers = [
        "ID",
        "Empleado",
        "Área",
        "Apartado",
        "Fecha solicitada",
        "Hora inicio",
        "Hora fin",
        "Cantidad",
        "Estado",
        "Nota empleado",
        "Nota supervisor",
        "Revisado por",
        "Fecha solicitud",
        "Fecha decisión",
    ]
    c_rows = [
        [
            c["id"],
            c["employee_name"],
            c["department"] or "-",
            CATEGORY_LABELS.get(c["category"], c["category"]),
            c["req_date"],
            c["start_time"] or "-",
            c["end_time"] or "-",
            c["amount"],
            STATUS_LABELS.get(c["status"], c["status"]),
            c["notes"] or "",
            c["decision_note"] or "",
            c["decided_by"] or "-",
            c["created_at"],
            c["decided_at"] or "-",
        ]
        for c in comp_requests
    ]
    _style_sheet(ws3, "Solicitudes de Compensación y Bloqueos", c_headers, c_rows)

    # Hoja 4: Empleados
    ws4 = wb.create_sheet("Empleados")
    e_headers = ["ID", "Nombre(s)", "Apellidos", "Nombre completo", "Correo", "Área / Depto.", "Cargo", "Estado", "Fecha alta", "Fecha baja"]
    e_rows = [
        [
            e["id"],
            e.get("first_name", "") or "-",
            e.get("last_name", "") or "-",
            e["full_name"],
            e.get("email", "") or "-",
            e["department"] or "-",
            e["role_title"] or "-",
            "Activo" if e["active"] else "Retirado",
            e["created_at"],
            e["deactivated_at"] or "-",
        ]
        for e in employees
    ]
    _style_sheet(ws4, "Listado de Empleados", e_headers, e_rows)

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
