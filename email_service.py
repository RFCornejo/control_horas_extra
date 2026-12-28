"""Servicio de notificaciones por correo al aprobar compensaciones.

Soporta dos modos de envío sin dependencias externas:
  - outlook: usa Outlook de escritorio en Windows vía PowerShell COM (automático, sin contraseñas).
  - smtp: usa smtplib estándar de Python (Microsoft 365, Gmail o servidor SMTP corporativo).
"""

from __future__ import annotations

import html
import os
import smtplib
import subprocess
import sys
from datetime import date
from email.message import EmailMessage
from pathlib import Path
from typing import Any

import db

_WEEKDAYS_ES = ("Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo")


def parse_email_list(raw: str) -> list[str]:
    """Convierte una cadena separada por comas o punto y coma en lista única de correos."""
    seen: set[str] = set()
    result: list[str] = []
    for part in (raw or "").replace(";", ",").split(","):
        addr = part.strip().lower()
        if addr and addr not in seen:
            seen.add(addr)
            result.append(addr)
    return result


def _format_date_es(iso_date: str) -> str:
    try:
        d = date.fromisoformat(iso_date)
        return f"{_WEEKDAYS_ES[d.weekday()]} {d.strftime('%d/%m/%Y')}"
    except ValueError:
        return iso_date


def _format_duration(ctx: dict[str, Any]) -> str:
    if ctx.get("category") == db.CATEGORY_HORAS:
        amt = float(ctx.get("amount") or 0.0)
        return f"{ctx.get('start_time', '')} – {ctx.get('end_time', '')} ({amt:.2f} h)"
    return "Día completo"


def build_approval_email(ctx: dict[str, Any], cfg: dict[str, str]) -> dict[str, Any]:
    """Construye asunto, destinatarios (Para/CC) y cuerpo texto/HTML del correo de aprobación."""
    emp_name = (ctx.get("employee_name") or "Colaborador").strip()
    category = ctx.get("category") or db.CATEGORY_HORAS
    if category == db.CATEGORY_HORAS:
        subject = f"Solicitud de Horas - {emp_name}"
    else:
        subject = f"Solicitud de Día - {emp_name}"

    to_addrs = parse_email_list(
        cfg.get("email_to") or "lcruz@mitsuiautomotriz.com, lvelasco@mitsuiautomotriz.com"
    )
    to_set = set(to_addrs)

    # Copia (CC): solo a todos los almaceneros cuando solicita un Almacenero.
    cc_candidates: list[str] = []
    emp_role = (ctx.get("employee_role") or "").strip().lower()
    emp_email = (ctx.get("employee_email") or "").strip().lower()
    if emp_role == "almacenero":
        cc_candidates.extend(ctx.get("almacenero_emails") or [])
    if emp_email:
        cc_candidates.append(emp_email)

    cc_addrs: list[str] = []
    seen_cc: set[str] = set()
    for addr in cc_candidates:
        clean = addr.strip().lower()
        if clean and clean not in to_set and clean not in seen_cc:
            seen_cc.add(clean)
            cc_addrs.append(clean)

    org_name = (cfg.get("org_name") or "Control de Horas Extra").strip()
    cat_label = db.CATEGORY_LABELS.get(category, category)
    fecha_txt = _format_date_es(str(ctx.get("req_date") or ""))
    horario_txt = _format_duration(ctx)
    req_note = (ctx.get("notes") or "").strip() or "Sin nota"
    dec_note = (ctx.get("decision_note") or "").strip() or "Sin observaciones"
    decided_by = (ctx.get("decided_by") or "-").strip()
    decided_at = str(ctx.get("decided_at") or "").replace("T", " ")
    role_dept = " · ".join(
        x for x in [(ctx.get("employee_department") or "").strip(), (ctx.get("employee_role") or "").strip()] if x
    ) or "-"

    body_text = (
        f"Se ha aprobado la siguiente solicitud de compensación ({org_name}):\n\n"
        f"- Solicitud N°: #{ctx.get('id')}\n"
        f"- Colaborador: {emp_name} ({role_dept})\n"
        f"- Tipo de compensación: {cat_label}\n"
        f"- Fecha aprobada: {fecha_txt}\n"
        f"- Horario / Duración: {horario_txt}\n"
        f"- Nota del colaborador: {req_note}\n"
        f"- Observación de aprobación: {dec_note}\n"
        f"- Aprobado por: {decided_by} ({decided_at})\n"
    )

    body_html = f"""\
<html>
<body style="font-family: Segoe UI, Arial, sans-serif; color: #0F172A; font-size: 14px; line-height: 1.5;">
  <p>Estimados,</p>
  <p>Se ha <strong>aprobado</strong> la siguiente solicitud de compensación en <strong>{html.escape(org_name)}</strong>:</p>
  <table style="border-collapse: collapse; width: 100%; max-width: 600px; border: 1px solid #CBD5E1;">
    <tr>
      <td style="padding: 8px 12px; background: #F8FAFC; border: 1px solid #CBD5E1; font-weight: 600; width: 190px;">Solicitud N°</td>
      <td style="padding: 8px 12px; border: 1px solid #CBD5E1;">#{html.escape(str(ctx.get('id', '')))}</td>
    </tr>
    <tr>
      <td style="padding: 8px 12px; background: #F8FAFC; border: 1px solid #CBD5E1; font-weight: 600;">Colaborador</td>
      <td style="padding: 8px 12px; border: 1px solid #CBD5E1;">{html.escape(emp_name)} ({html.escape(role_dept)})</td>
    </tr>
    <tr>
      <td style="padding: 8px 12px; background: #F8FAFC; border: 1px solid #CBD5E1; font-weight: 600;">Tipo de compensación</td>
      <td style="padding: 8px 12px; border: 1px solid #CBD5E1;">{html.escape(cat_label)}</td>
    </tr>
    <tr>
      <td style="padding: 8px 12px; background: #F8FAFC; border: 1px solid #CBD5E1; font-weight: 600;">Fecha aprobada</td>
      <td style="padding: 8px 12px; border: 1px solid #CBD5E1;">{html.escape(fecha_txt)}</td>
    </tr>
    <tr>
      <td style="padding: 8px 12px; background: #F8FAFC; border: 1px solid #CBD5E1; font-weight: 600;">Horario / Duración</td>
      <td style="padding: 8px 12px; border: 1px solid #CBD5E1;">{html.escape(horario_txt)}</td>
    </tr>
    <tr>
      <td style="padding: 8px 12px; background: #F8FAFC; border: 1px solid #CBD5E1; font-weight: 600;">Nota de solicitud</td>
      <td style="padding: 8px 12px; border: 1px solid #CBD5E1;">{html.escape(req_note)}</td>
    </tr>
    <tr>
      <td style="padding: 8px 12px; background: #F8FAFC; border: 1px solid #CBD5E1; font-weight: 600;">Observación de aprobación</td>
      <td style="padding: 8px 12px; border: 1px solid #CBD5E1;">{html.escape(dec_note)}</td>
    </tr>
    <tr>
      <td style="padding: 8px 12px; background: #F8FAFC; border: 1px solid #CBD5E1; font-weight: 600;">Aprobado por</td>
      <td style="padding: 8px 12px; border: 1px solid #CBD5E1;">{html.escape(decided_by)} · {html.escape(decided_at)}</td>
    </tr>
  </table>
  <p style="color: #64748B; font-size: 12px; margin-top: 16px;">
    Correo generado automáticamente por {html.escape(org_name)}.
  </p>
</body>
</html>
"""

    return {
        "to_addrs": to_addrs,
        "cc_addrs": cc_addrs,
        "subject": subject,
        "body_text": body_text,
        "body_html": body_html,
    }


def _send_via_outlook(
    to_addrs: list[str],
    cc_addrs: list[str],
    subject: str,
    body_html: str,
) -> tuple[bool, str]:
    if sys.platform != "win32":
        return False, "El envío por Outlook de escritorio solo está disponible en Windows. Usa modo SMTP."

    ps_script = (
        "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8; "
        "$ErrorActionPreference = 'Stop'; "
        "$outlook = New-Object -ComObject Outlook.Application; "
        "$mail = $outlook.CreateItem(0); "
        "$mail.To = $env:CTRL_MAIL_TO; "
        "$mail.CC = $env:CTRL_MAIL_CC; "
        "$mail.Subject = $env:CTRL_MAIL_SUBJECT; "
        "$mail.HTMLBody = $env:CTRL_MAIL_HTML; "
        "$mail.Send();"
    )

    env = os.environ.copy()
    env["CTRL_MAIL_TO"] = "; ".join(to_addrs)
    env["CTRL_MAIL_CC"] = "; ".join(cc_addrs)
    env["CTRL_MAIL_SUBJECT"] = subject
    env["CTRL_MAIL_HTML"] = body_html

    try:
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
            env=env,
            capture_output=True,
            text=True,
            encoding="utf-8",
            errors="replace",
            timeout=25,
        )
    except subprocess.TimeoutExpired:
        return False, "Outlook tardó demasiado en responder (tiempo agotado)."
    except OSError as exc:
        return False, f"No se pudo iniciar PowerShell para Outlook: {exc}"

    if proc.returncode != 0:
        err = (proc.stderr or proc.stdout or "").strip()
        return (
            False,
            f"No se pudo enviar vía Outlook de escritorio ({err or 'verifica que Outlook clásico esté abierto'}). "
            "Si usas el Nuevo Outlook, cambia a modo SMTP en Configuración.",
        )

    return True, "Correo enviado automáticamente vía Outlook."


def _send_via_smtp(
    to_addrs: list[str],
    cc_addrs: list[str],
    subject: str,
    body_text: str,
    body_html: str,
    cfg: dict[str, str],
) -> tuple[bool, str]:
    host = (cfg.get("smtp_host") or "").strip()
    user = (cfg.get("smtp_user") or "").strip()
    password = cfg.get("smtp_password") or ""
    use_tls = cfg.get("smtp_use_tls", "1") == "1"
    try:
        port = int(cfg.get("smtp_port") or 587)
    except ValueError:
        return False, "Puerto SMTP inválido en Configuración."

    if not host or not user or not password:
        return False, "Faltan credenciales SMTP (servidor, correo o contraseña) en Configuración."

    msg = EmailMessage()
    msg["From"] = user
    msg["To"] = ", ".join(to_addrs)
    if cc_addrs:
        msg["Cc"] = ", ".join(cc_addrs)
    msg["Subject"] = subject
    msg.set_content(body_text)
    msg.add_alternative(body_html, subtype="html")

    recipients = to_addrs + cc_addrs
    try:
        if port == 465 and not use_tls:
            with smtplib.SMTP_SSL(host, port, timeout=15) as server:
                server.login(user, password)
                server.send_message(msg, to_addrs=recipients)
        else:
            with smtplib.SMTP(host, port, timeout=15) as server:
                server.ehlo()
                if use_tls:
                    server.starttls()
                    server.ehlo()
                server.login(user, password)
                server.send_message(msg, to_addrs=recipients)
    except smtplib.SMTPAuthenticationError:
        return False, "Autenticación SMTP rechazada. Verifica el correo y contraseña (o contraseña de aplicación)."
    except (smtplib.SMTPException, OSError) as exc:
        return False, f"Error al enviar correo por SMTP: {exc}"

    return True, "Correo enviado automáticamente por SMTP."


def send_email(
    to_addrs: list[str],
    cc_addrs: list[str],
    subject: str,
    body_text: str,
    body_html: str,
    cfg: dict[str, str],
) -> tuple[bool, str]:
    """Envía un correo según el método configurado ('outlook' o 'smtp')."""
    if cfg.get("email_enabled", "1") != "1":
        return False, "Las notificaciones por correo están desactivadas en Configuración."
    if not to_addrs:
        return False, "No hay destinatarios principales configurados."

    mode = (cfg.get("email_mode") or "outlook").strip().lower()
    if mode == "smtp":
        return _send_via_smtp(to_addrs, cc_addrs, subject, body_text, body_html, cfg)
    return _send_via_outlook(to_addrs, cc_addrs, subject, body_html)


def notify_compensation_approved(
    request_id: int,
    db_path: Path | str | None = None,
) -> tuple[bool, str]:
    """Envía la notificación por correo correspondiente a una solicitud aprobada."""
    cfg = db.get_config(db_path)
    if cfg.get("email_enabled", "1") != "1":
        return True, "Notificaciones por correo desactivadas."

    ctx = db.get_compensation_notification_context(request_id, db_path=db_path)
    if not ctx:
        return False, "No se encontraron datos de la solicitud para enviar el correo."

    payload = build_approval_email(ctx, cfg)
    ok, msg = send_email(
        to_addrs=payload["to_addrs"],
        cc_addrs=payload["cc_addrs"],
        subject=payload["subject"],
        body_text=payload["body_text"],
        body_html=payload["body_html"],
        cfg=cfg,
    )
    if ok:
        cc_info = f" (CC: {', '.join(payload['cc_addrs'])})" if payload["cc_addrs"] else ""
        return True, f"Correo enviado a {', '.join(payload['to_addrs'])}{cc_info}."
    return False, msg


def send_test_email(cfg: dict[str, str], target_email: str) -> tuple[bool, str]:
    """Envía un correo de prueba con la configuración actual."""
    targets = parse_email_list(target_email)
    if not targets:
        return False, "Ingresa un correo de destino válido para la prueba."

    org_name = (cfg.get("org_name") or "Control de Horas Extra").strip()
    subject = f"Prueba de notificación - {org_name}"
    body_text = f"Este es un correo de prueba enviado desde {org_name}."
    body_html = (
        f"<html><body style='font-family: Segoe UI, Arial, sans-serif;'>"
        f"<p>Este es un <strong>correo de prueba</strong> enviado desde <strong>{html.escape(org_name)}</strong>.</p>"
        f"<p>Si recibiste este mensaje, el envío automático al aprobar compensaciones está listo.</p>"
        f"</body></html>"
    )
    test_cfg = dict(cfg)
    test_cfg["email_enabled"] = "1"
    return send_email(targets, [], subject, body_text, body_html, test_cfg)
