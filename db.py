"""Capa de datos y reglas de negocio para Control de Horas Extra y Compensaciones.

Usa SQLite con transacciones BEGIN IMMEDIATE para evitar reservas duplicadas
(bloqueo global de horarios/días) y garantizar saldos independientes por apartado:
  - horas: se compensan únicamente con horas
  - dia_regular: días entre semana (L-V), se compensan únicamente con días L-V
  - dia_sabado: días sábado, se compensan únicamente con días sábado
"""

from __future__ import annotations

import hashlib
import hmac
import re
import secrets
import sqlite3
import unicodedata
from datetime import date, datetime
from pathlib import Path
from typing import Any, Iterable

BASE_DIR = Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "data"
DEFAULT_DB_PATH = DATA_DIR / "control_horas_extra.db"

CATEGORY_HORAS = "horas"
CATEGORY_DIA_REGULAR = "dia_regular"
CATEGORY_DIA_SABADO = "dia_sabado"
ALL_CATEGORIES = (CATEGORY_HORAS, CATEGORY_DIA_REGULAR, CATEGORY_DIA_SABADO)
FULL_DAY_CATEGORIES = (CATEGORY_DIA_REGULAR, CATEGORY_DIA_SABADO)

CATEGORY_LABELS: dict[str, str] = {
    CATEGORY_HORAS: "Horas",
    CATEGORY_DIA_REGULAR: "Día entre semana (L-V)",
    CATEGORY_DIA_SABADO: "Día sábado",
}

CATEGORY_SHORT_LABELS: dict[str, str] = {
    CATEGORY_HORAS: "Horas",
    CATEGORY_DIA_REGULAR: "Día L-V",
    CATEGORY_DIA_SABADO: "Sábado",
}

STATUS_PENDIENTE = "pendiente"
STATUS_APROBADO = "aprobado"
STATUS_RECHAZADO = "rechazado"
STATUS_CANCELADO = "cancelado"
ACTIVE_BLOCK_STATUSES = (STATUS_PENDIENTE, STATUS_APROBADO)

STATUS_LABELS: dict[str, str] = {
    STATUS_PENDIENTE: "Pendiente",
    STATUS_APROBADO: "Aprobado",
    STATUS_RECHAZADO: "Rechazado",
    STATUS_CANCELADO: "Cancelado",
}

DEFAULT_AUTH_USERNAME = "rfuentes"
DEFAULT_AUTH_PASSWORD = "Brandy20262026$$$$"

DEFAULT_CONFIG: dict[str, str] = {
    "org_name": "Control de Horas Extra",
    "work_start_hour": "08:00",
    "work_end_hour": "17:00",
    "sat_start_hour": "08:00",
    "sat_end_hour": "13:00",
    "auth_username": DEFAULT_AUTH_USERNAME,
    "email_enabled": "1",
    "email_mode": "outlook",
    "email_to": "lcruz@mitsuiautomotriz.com, lvelasco@mitsuiautomotriz.com",
    "smtp_host": "smtp.office365.com",
    "smtp_port": "587",
    "smtp_user": "",
    "smtp_password": "",
    "smtp_use_tls": "1",
}

PBKDF2_ITERATIONS = 200_000


class DomainError(ValueError):
    """Error de validación o regla de negocio con mensaje amigable para el usuario."""


def _now_iso() -> str:
    return datetime.now().isoformat(timespec="seconds")


def _resolve_db_path(db_path: Path | str | None) -> Path:
    return Path(db_path) if db_path is not None else DEFAULT_DB_PATH


def _connect(db_path: Path | str | None = None, *, transactional: bool = False) -> sqlite3.Connection:
    path = _resolve_db_path(db_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(
        str(path),
        timeout=10.0,
        isolation_level=None if transactional else "",
        check_same_thread=False,
    )
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON;")
    conn.execute("PRAGMA busy_timeout = 5000;")
    return conn


def init_db(db_path: Path | str | None = None) -> None:
    """Inicializa el esquema SQLite, ajustes por defecto y credenciales iniciales."""
    conn = _connect(db_path)
    try:
        conn.execute("PRAGMA journal_mode = WAL;")
        conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS config (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            );

            CREATE TABLE IF NOT EXISTS employees (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                full_name TEXT NOT NULL UNIQUE COLLATE NOCASE,
                first_name TEXT NOT NULL DEFAULT '',
                last_name TEXT NOT NULL DEFAULT '',
                email TEXT NOT NULL DEFAULT '',
                department TEXT NOT NULL DEFAULT '',
                role_title TEXT NOT NULL DEFAULT '',
                active INTEGER NOT NULL DEFAULT 1 CHECK(active IN (0, 1)),
                created_at TEXT NOT NULL,
                deactivated_at TEXT
            );

            CREATE TABLE IF NOT EXISTS overtime_entries (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                employee_id INTEGER NOT NULL REFERENCES employees(id),
                category TEXT NOT NULL CHECK(category IN ('horas', 'dia_regular', 'dia_sabado')),
                work_date TEXT NOT NULL,
                start_time TEXT,
                end_time TEXT,
                amount REAL NOT NULL CHECK(amount > 0),
                reason TEXT NOT NULL DEFAULT '',
                recorded_by TEXT NOT NULL DEFAULT 'rfuentes',
                created_at TEXT NOT NULL
            );

            CREATE INDEX IF NOT EXISTS idx_overtime_emp_cat
                ON overtime_entries(employee_id, category);
            CREATE INDEX IF NOT EXISTS idx_overtime_date
                ON overtime_entries(work_date);

            CREATE TABLE IF NOT EXISTS compensation_requests (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                employee_id INTEGER NOT NULL REFERENCES employees(id),
                category TEXT NOT NULL CHECK(category IN ('horas', 'dia_regular', 'dia_sabado')),
                req_date TEXT NOT NULL,
                start_time TEXT,
                end_time TEXT,
                amount REAL NOT NULL CHECK(amount > 0),
                notes TEXT NOT NULL DEFAULT '',
                status TEXT NOT NULL DEFAULT 'pendiente'
                    CHECK(status IN ('pendiente', 'aprobado', 'rechazado', 'cancelado')),
                created_at TEXT NOT NULL,
                decided_at TEXT,
                decided_by TEXT,
                decision_note TEXT NOT NULL DEFAULT ''
            );

            CREATE INDEX IF NOT EXISTS idx_comp_date_status
                ON compensation_requests(req_date, status);
            CREATE INDEX IF NOT EXISTS idx_comp_emp_cat_status
                ON compensation_requests(employee_id, category, status);

            CREATE TABLE IF NOT EXISTS audit_log (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                actor TEXT NOT NULL,
                action TEXT NOT NULL,
                details TEXT NOT NULL,
                created_at TEXT NOT NULL
            );
            """
        )
        # Migración segura de columnas nuevas en employees si la BD ya existía
        emp_cols = {r["name"] for r in conn.execute("PRAGMA table_info(employees)").fetchall()}
        for col_name in ("first_name", "last_name", "email"):
            if col_name not in emp_cols:
                conn.execute(f"ALTER TABLE employees ADD COLUMN {col_name} TEXT NOT NULL DEFAULT ''")
        # Backfill simple si hay filas antiguas sin first_name/last_name
        rows_missing = conn.execute(
            "SELECT id, full_name FROM employees WHERE first_name = '' AND full_name != ''"
        ).fetchall()
        for r in rows_missing:
            parts = r["full_name"].strip().split(maxsplit=1)
            fn = parts[0] if parts else ""
            ln = parts[1] if len(parts) > 1 else ""
            conn.execute(
                "UPDATE employees SET first_name = ?, last_name = ? WHERE id = ?",
                (fn, ln, r["id"]),
            )

        for key, value in DEFAULT_CONFIG.items():
            conn.execute(
                "INSERT OR IGNORE INTO config (key, value) VALUES (?, ?)",
                (key, value),
            )
        # Asegura que el usuario/contraseña de autorización existan listos desde el primer uso
        existing_hash = conn.execute(
            "SELECT value FROM config WHERE key = 'auth_password_hash'"
        ).fetchone()
        if not existing_hash:
            conn.execute(
                "INSERT OR REPLACE INTO config (key, value) VALUES ('auth_username', ?)",
                (DEFAULT_AUTH_USERNAME,),
            )
            conn.execute(
                "INSERT OR REPLACE INTO config (key, value) VALUES ('auth_password_hash', ?)",
                (hash_password(DEFAULT_AUTH_PASSWORD),),
            )
        conn.commit()
    finally:
        conn.close()


def _log_audit(conn: sqlite3.Connection, actor: str, action: str, details: str) -> None:
    conn.execute(
        "INSERT INTO audit_log (actor, action, details, created_at) VALUES (?, ?, ?, ?)",
        (actor, action, details, _now_iso()),
    )


# ---------------------------------------------------------------------------
# Autenticación (solo para registrar tiempo extra y aprobar/rechazar)
# ---------------------------------------------------------------------------

def hash_password(password: str) -> str:
    salt = secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt.encode("utf-8"),
        PBKDF2_ITERATIONS,
    ).hex()
    return f"pbkdf2_sha256${PBKDF2_ITERATIONS}${salt}${digest}"


def verify_password(password: str, stored_hash: str | None) -> bool:
    if not password or not stored_hash:
        return False
    parts = stored_hash.split("$")
    if len(parts) != 4 or parts[0] != "pbkdf2_sha256":
        return False
    _, iter_str, salt, expected = parts
    try:
        iterations = int(iter_str)
    except ValueError:
        return False
    actual = hashlib.pbkdf2_hmac(
        "sha256",
        password.encode("utf-8"),
        salt.encode("utf-8"),
        iterations,
    ).hex()
    return hmac.compare_digest(actual, expected)


def get_config(db_path: Path | str | None = None) -> dict[str, str]:
    conn = _connect(db_path)
    try:
        rows = conn.execute("SELECT key, value FROM config").fetchall()
        data = dict(DEFAULT_CONFIG)
        for row in rows:
            data[row["key"]] = row["value"]
        return data
    finally:
        conn.close()


def verify_credentials(username: str, password: str, db_path: Path | str | None = None) -> bool:
    """Valida usuario y contraseña autorizados para registro y aprobación."""
    cfg = get_config(db_path)
    expected_user = (cfg.get("auth_username") or DEFAULT_AUTH_USERNAME).strip().lower()
    given_user = (username or "").strip().lower()
    user_ok = hmac.compare_digest(given_user, expected_user)
    pw_ok = verify_password(password, cfg.get("auth_password_hash"))
    return bool(user_ok and pw_ok)


def update_credentials(
    new_username: str,
    new_password: str,
    actor: str = DEFAULT_AUTH_USERNAME,
    db_path: Path | str | None = None,
) -> None:
    clean_user = (new_username or "").strip()
    if len(clean_user) < 2:
        raise DomainError("El usuario debe tener al menos 2 caracteres.")
    if not new_password or len(new_password) < 4:
        raise DomainError("La contraseña debe tener al menos 4 caracteres.")

    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        conn.execute(
            "INSERT OR REPLACE INTO config (key, value) VALUES ('auth_username', ?)",
            (clean_user,),
        )
        conn.execute(
            "INSERT OR REPLACE INTO config (key, value) VALUES ('auth_password_hash', ?)",
            (hash_password(new_password),),
        )
        _log_audit(conn, actor, "cambio_credenciales", f"Se actualizaron las credenciales (usuario: '{clean_user}').")
        conn.execute("COMMIT")
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


def update_settings(
    org_name: str,
    work_start_hour: str,
    work_end_hour: str,
    sat_start_hour: str,
    sat_end_hour: str,
    actor: str = "usuario",
    db_path: Path | str | None = None,
) -> None:
    ws = parse_hhmm(work_start_hour)
    we = parse_hhmm(work_end_hour)
    if ws >= we:
        raise DomainError("La hora de inicio L-V debe ser anterior a la hora de fin.")
    ss = parse_hhmm(sat_start_hour)
    se = parse_hhmm(sat_end_hour)
    if ss >= se:
        raise DomainError("La hora de inicio de sábado debe ser anterior a la hora de fin.")

    clean_org = (org_name or "").strip() or "Control de Horas Extra"
    updates = {
        "org_name": clean_org,
        "work_start_hour": format_hhmm(ws),
        "work_end_hour": format_hhmm(we),
        "sat_start_hour": format_hhmm(ss),
        "sat_end_hour": format_hhmm(se),
    }

    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        for key, value in updates.items():
            conn.execute(
                "INSERT OR REPLACE INTO config (key, value) VALUES (?, ?)",
                (key, value),
            )
        _log_audit(
            conn,
            actor,
            "actualizacion_ajustes",
            f"Org='{clean_org}', L-V {updates['work_start_hour']}-{updates['work_end_hour']}, "
            f"Sáb {updates['sat_start_hour']}-{updates['sat_end_hour']}",
        )
        conn.execute("COMMIT")
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


def update_email_settings(
    email_enabled: bool,
    email_mode: str,
    email_to: str,
    smtp_host: str = "smtp.office365.com",
    smtp_port: int | str = 587,
    smtp_user: str = "",
    smtp_password: str = "",
    smtp_use_tls: bool = True,
    actor: str = "usuario",
    db_path: Path | str | None = None,
) -> None:
    """Guarda la configuración de notificaciones por correo al aprobar compensaciones."""
    mode = (email_mode or "outlook").strip().lower()
    if mode not in ("outlook", "smtp"):
        raise DomainError("Método de envío inválido (use 'outlook' o 'smtp').")

    raw_to = (email_to or "").replace(";", ",")
    to_list = [_validate_email(part) for part in raw_to.split(",") if part.strip()]
    if email_enabled and not to_list:
        raise DomainError("Debe indicar al menos un destinatario principal (Para).")

    try:
        port_num = int(smtp_port)
    except (TypeError, ValueError) as exc:
        raise DomainError("El puerto SMTP debe ser un número entero.") from exc
    if not (1 <= port_num <= 65535):
        raise DomainError("El puerto SMTP debe estar entre 1 y 65535.")

    clean_host = (smtp_host or "").strip()
    clean_user = (smtp_user or "").strip()
    if clean_user:
        clean_user = _validate_email(clean_user)

    if email_enabled and mode == "smtp":
        if not clean_host:
            raise DomainError("Debe indicar el servidor SMTP.")
        if not clean_user:
            raise DomainError("Debe indicar el correo remitente SMTP.")
        if not (smtp_password or "").strip():
            raise DomainError("Debe indicar la contraseña SMTP.")

    updates = {
        "email_enabled": "1" if email_enabled else "0",
        "email_mode": mode,
        "email_to": ", ".join(to_list),
        "smtp_host": clean_host or "smtp.office365.com",
        "smtp_port": str(port_num),
        "smtp_user": clean_user,
        "smtp_password": smtp_password or "",
        "smtp_use_tls": "1" if smtp_use_tls else "0",
    }

    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        for key, value in updates.items():
            conn.execute(
                "INSERT OR REPLACE INTO config (key, value) VALUES (?, ?)",
                (key, value),
            )
        _log_audit(
            conn,
            actor,
            "actualizacion_correo",
            f"Notificaciones={'ON' if email_enabled else 'OFF'}, modo={mode}, para={updates['email_to']}",
        )
        conn.execute("COMMIT")
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Validadores de fecha y hora
# ---------------------------------------------------------------------------

def parse_iso_date(value: date | str) -> date:
    if isinstance(value, date):
        return value
    try:
        return date.fromisoformat(str(value).strip())
    except ValueError as exc:
        raise DomainError(f"Fecha inválida: {value}") from exc


def parse_hhmm(value: str) -> int:
    text = str(value).strip()
    parts = text.split(":")
    if len(parts) < 2:
        raise DomainError(f"Hora inválida: {value}. Use el formato HH:MM.")
    try:
        hh = int(parts[0])
        mm = int(parts[1])
    except ValueError as exc:
        raise DomainError(f"Hora inválida: {value}. Use el formato HH:MM.") from exc
    if not (0 <= hh <= 23 and 0 <= mm <= 59):
        if hh == 24 and mm == 0:
            return 24 * 60
        raise DomainError(f"Hora fuera de rango: {value}.")
    return hh * 60 + mm


def format_hhmm(minutes: int) -> str:
    return f"{minutes // 60:02d}:{minutes % 60:02d}"


def hours_between(start_time: str, end_time: str) -> float:
    start_m = parse_hhmm(start_time)
    end_m = parse_hhmm(end_time)
    if start_m >= end_m:
        raise DomainError("La hora de fin debe ser posterior a la hora de inicio.")
    return round((end_m - start_m) / 60.0, 2)


def is_weekday(d: date) -> bool:
    return d.weekday() < 5


def is_saturday(d: date) -> bool:
    return d.weekday() == 5


def _validate_category_date(category: str, d: date) -> None:
    if category not in ALL_CATEGORIES:
        raise DomainError(f"Categoría inválida: {category}")
    if category == CATEGORY_DIA_REGULAR and not is_weekday(d):
        if d.weekday() == 5:
            raise DomainError(
                f"La fecha {d.isoformat()} es sábado. Use el apartado 'Día sábado' para días sábados."
            )
        raise DomainError(
            f"La fecha {d.isoformat()} es domingo. 'Día entre semana (L-V)' solo admite de lunes a viernes."
        )
    if category == CATEGORY_DIA_SABADO and not is_saturday(d):
        raise DomainError(
            f"La fecha {d.isoformat()} no es sábado. El apartado 'Día sábado' solo admite fechas en sábado."
        )


def _times_overlap(start_a: str, end_a: str, start_b: str, end_b: str) -> bool:
    a0, a1 = parse_hhmm(start_a), parse_hhmm(end_a)
    b0, b1 = parse_hhmm(start_b), parse_hhmm(end_b)
    return a0 < b1 and a1 > b0


def _ranges_conflict(
    cat_new: str,
    start_new: str | None,
    end_new: str | None,
    cat_existing: str,
    start_existing: str | None,
    end_existing: str | None,
) -> bool:
    """Determina si dos solicitudes en la misma fecha se solapan."""
    if cat_new in FULL_DAY_CATEGORIES or cat_existing in FULL_DAY_CATEGORIES:
        return True
    if not start_new or not end_new or not start_existing or not end_existing:
        return True
    return _times_overlap(start_new, end_new, start_existing, end_existing)


# ---------------------------------------------------------------------------
# Empleados
# ---------------------------------------------------------------------------

def list_employees(include_inactive: bool = False, db_path: Path | str | None = None) -> list[dict[str, Any]]:
    conn = _connect(db_path)
    try:
        if include_inactive:
            rows = conn.execute(
                "SELECT * FROM employees ORDER BY active DESC, full_name COLLATE NOCASE ASC"
            ).fetchall()
        else:
            rows = conn.execute(
                "SELECT * FROM employees WHERE active = 1 ORDER BY full_name COLLATE NOCASE ASC"
            ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def get_employee(employee_id: int, db_path: Path | str | None = None) -> dict[str, Any] | None:
    conn = _connect(db_path)
    try:
        row = conn.execute("SELECT * FROM employees WHERE id = ?", (employee_id,)).fetchone()
        return dict(row) if row else None
    finally:
        conn.close()


EMAIL_DOMAIN = "mitsuiautomotriz.com"


def _slug_ascii(text: str) -> str:
    norm = unicodedata.normalize("NFKD", (text or "").strip())
    ascii_txt = "".join(ch for ch in norm if not unicodedata.combining(ch))
    return re.sub(r"[^a-zA-Z0-9]", "", ascii_txt).lower()


def generate_corporate_email(first_name: str, last_name: str, domain: str = EMAIL_DOMAIN) -> str:
    """Genera correo: inicial del primer nombre + primer apellido + @mitsuiautomotriz.com."""
    fn_parts = (first_name or "").strip().split()
    ln_parts = (last_name or "").strip().split()
    if not fn_parts or not ln_parts:
        return ""
    fn_slug = _slug_ascii(fn_parts[0])
    ln_slug = _slug_ascii(ln_parts[0])
    if not fn_slug or not ln_slug:
        return ""
    return f"{fn_slug[0]}{ln_slug}@{domain}"


def _resolve_employee_names(
    full_name: str = "",
    first_name: str = "",
    last_name: str = "",
) -> tuple[str, str, str]:
    fn = " ".join((first_name or "").split())
    ln = " ".join((last_name or "").split())
    if fn or ln:
        if not fn:
            raise DomainError("Debe ingresar el nombre del empleado.")
        if not ln:
            raise DomainError("Debe ingresar el apellido del empleado.")
        combined = f"{fn} {ln}".strip()
        return combined, fn, ln
    combined = " ".join((full_name or "").split())
    if len(combined) < 2:
        raise DomainError("El nombre del empleado debe tener al menos 2 caracteres.")
    parts = combined.split(maxsplit=1)
    return combined, parts[0], (parts[1] if len(parts) > 1 else "")


def _validate_email(email: str) -> str:
    clean = (email or "").strip().lower()
    if not clean:
        return ""
    if " " in clean or "@" not in clean or "." not in clean.split("@")[-1]:
        raise DomainError(f"El correo '{clean}' no tiene un formato válido.")
    return clean


def add_employee(
    full_name: str = "",
    department: str = "",
    role_title: str = "",
    actor: str = "usuario",
    db_path: Path | str | None = None,
    *,
    first_name: str = "",
    last_name: str = "",
    email: str = "",
) -> int:
    name, fn, ln = _resolve_employee_names(full_name, first_name, last_name)
    dept = (department or "").strip()
    role = (role_title or "").strip()
    clean_email = _validate_email(email) if email.strip() else generate_corporate_email(fn, ln)

    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        dup = conn.execute(
            "SELECT id, active FROM employees WHERE full_name = ? COLLATE NOCASE", (name,)
        ).fetchone()
        if dup:
            if dup["active"] == 1:
                raise DomainError(f"Ya existe un empleado activo llamado '{name}'.")
            raise DomainError(
                f"Ya existe un empleado retirado llamado '{name}'. Puedes reactivarlo desde la lista de inactivos."
            )
        cur = conn.execute(
            """
            INSERT INTO employees (full_name, first_name, last_name, email, department, role_title, active, created_at)
            VALUES (?, ?, ?, ?, ?, ?, 1, ?)
            """,
            (name, fn, ln, clean_email, dept, role, _now_iso()),
        )
        emp_id = int(cur.lastrowid)
        _log_audit(
            conn,
            actor,
            "agregar_empleado",
            f"Alta de empleado #{emp_id}: {name} ({clean_email or 'Sin correo'} | {dept or 'Sin área'}).",
        )
        conn.execute("COMMIT")
        return emp_id
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


def update_employee(
    employee_id: int,
    full_name: str = "",
    department: str = "",
    role_title: str = "",
    actor: str = "usuario",
    db_path: Path | str | None = None,
    *,
    first_name: str = "",
    last_name: str = "",
    email: str | None = None,
) -> None:
    name, fn, ln = _resolve_employee_names(full_name, first_name, last_name)
    dept = (department or "").strip()
    role = (role_title or "").strip()

    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        emp = conn.execute("SELECT * FROM employees WHERE id = ?", (employee_id,)).fetchone()
        if not emp:
            raise DomainError("Empleado no encontrado.")
        dup = conn.execute(
            "SELECT id FROM employees WHERE full_name = ? COLLATE NOCASE AND id != ?",
            (name, employee_id),
        ).fetchone()
        if dup:
            raise DomainError(f"Ya existe otro empleado registrado como '{name}'.")
        final_email = _validate_email(email) if email is not None else emp["email"]
        conn.execute(
            """
            UPDATE employees
            SET full_name = ?, first_name = ?, last_name = ?, email = ?, department = ?, role_title = ?
            WHERE id = ?
            """,
            (name, fn, ln, final_email, dept, role, employee_id),
        )
        _log_audit(
            conn,
            actor,
            "editar_empleado",
            f"Empleado #{employee_id}: '{emp['full_name']}' -> '{name}' ({final_email or 'Sin correo'} | "
            f"{dept or 'Sin área'} / {role or 'Sin cargo'}).",
        )
        conn.execute("COMMIT")
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


def get_employee_summary_for_removal(employee_id: int, db_path: Path | str | None = None) -> dict[str, Any]:
    emp = get_employee(employee_id, db_path)
    if not emp:
        raise DomainError("Empleado no encontrado.")
    balances = get_employee_balances(employee_id, db_path)
    conn = _connect(db_path)
    try:
        ot_count = conn.execute(
            "SELECT COUNT(*) AS cnt FROM overtime_entries WHERE employee_id = ?", (employee_id,)
        ).fetchone()["cnt"]
        req_count = conn.execute(
            "SELECT COUNT(*) AS cnt FROM compensation_requests WHERE employee_id = ?", (employee_id,)
        ).fetchone()["cnt"]
        pending_count = conn.execute(
            "SELECT COUNT(*) AS cnt FROM compensation_requests WHERE employee_id = ? AND status = 'pendiente'",
            (employee_id,),
        ).fetchone()["cnt"]
    finally:
        conn.close()
    return {
        "employee": emp,
        "balances": balances,
        "overtime_count": ot_count,
        "request_count": req_count,
        "pending_count": pending_count,
        "can_delete_permanently": (ot_count == 0 and req_count == 0),
    }


def deactivate_employee(
    employee_id: int,
    actor: str = "usuario",
    db_path: Path | str | None = None,
) -> None:
    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        emp = conn.execute("SELECT * FROM employees WHERE id = ?", (employee_id,)).fetchone()
        if not emp:
            raise DomainError("Empleado no encontrado.")
        if emp["active"] == 0:
            raise DomainError("Este empleado ya se encuentra retirado/inactivo.")
        conn.execute(
            "UPDATE employees SET active = 0, deactivated_at = ? WHERE id = ?",
            (_now_iso(), employee_id),
        )
        _log_audit(conn, actor, "retirar_empleado", f"Baja lógica de empleado #{employee_id}: {emp['full_name']}.")
        conn.execute("COMMIT")
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


def reactivate_employee(
    employee_id: int,
    actor: str = "usuario",
    db_path: Path | str | None = None,
) -> None:
    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        emp = conn.execute("SELECT * FROM employees WHERE id = ?", (employee_id,)).fetchone()
        if not emp:
            raise DomainError("Empleado no encontrado.")
        if emp["active"] == 1:
            raise DomainError("Este empleado ya se encuentra activo.")
        conn.execute(
            "UPDATE employees SET active = 1, deactivated_at = NULL WHERE id = ?",
            (employee_id,),
        )
        _log_audit(conn, actor, "reactivar_empleado", f"Reactivación de empleado #{employee_id}: {emp['full_name']}.")
        conn.execute("COMMIT")
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


def delete_employee_permanently(
    employee_id: int,
    actor: str = "usuario",
    db_path: Path | str | None = None,
) -> None:
    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        emp = conn.execute("SELECT * FROM employees WHERE id = ?", (employee_id,)).fetchone()
        if not emp:
            raise DomainError("Empleado no encontrado.")
        ot_count = conn.execute(
            "SELECT COUNT(*) AS cnt FROM overtime_entries WHERE employee_id = ?", (employee_id,)
        ).fetchone()["cnt"]
        req_count = conn.execute(
            "SELECT COUNT(*) AS cnt FROM compensation_requests WHERE employee_id = ?", (employee_id,)
        ).fetchone()["cnt"]
        if ot_count > 0 or req_count > 0:
            raise DomainError(
                "No se puede eliminar definitivamente porque el empleado tiene historial registrado. "
                "Use 'Retirar empleado' para darlo de baja conservando el historial."
            )
        conn.execute("DELETE FROM employees WHERE id = ?", (employee_id,))
        _log_audit(
            conn,
            actor,
            "eliminar_empleado_permanente",
            f"Eliminación definitiva de empleado sin historial #{employee_id}: {emp['full_name']}.",
        )
        conn.execute("COMMIT")
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Saldos por apartado (horas / días L-V / sábados)
# ---------------------------------------------------------------------------

def _get_balances_conn(conn: sqlite3.Connection, employee_id: int) -> dict[str, dict[str, float]]:
    result: dict[str, dict[str, float]] = {
        cat: {"earned": 0.0, "approved": 0.0, "pending": 0.0, "committed": 0.0, "available": 0.0}
        for cat in ALL_CATEGORIES
    }
    ot_rows = conn.execute(
        """
        SELECT category, COALESCE(SUM(amount), 0.0) AS total
        FROM overtime_entries
        WHERE employee_id = ?
        GROUP BY category
        """,
        (employee_id,),
    ).fetchall()
    for r in ot_rows:
        result[r["category"]]["earned"] = round(float(r["total"]), 2)

    req_rows = conn.execute(
        """
        SELECT category, status, COALESCE(SUM(amount), 0.0) AS total
        FROM compensation_requests
        WHERE employee_id = ? AND status IN ('aprobado', 'pendiente')
        GROUP BY category, status
        """,
        (employee_id,),
    ).fetchall()
    for r in req_rows:
        cat = r["category"]
        if r["status"] == STATUS_APROBADO:
            result[cat]["approved"] = round(float(r["total"]), 2)
        elif r["status"] == STATUS_PENDIENTE:
            result[cat]["pending"] = round(float(r["total"]), 2)

    for cat in ALL_CATEGORIES:
        committed = round(result[cat]["approved"] + result[cat]["pending"], 2)
        result[cat]["committed"] = committed
        result[cat]["available"] = round(result[cat]["earned"] - committed, 2)
    return result


def get_employee_balances(employee_id: int, db_path: Path | str | None = None) -> dict[str, dict[str, float]]:
    conn = _connect(db_path)
    try:
        return _get_balances_conn(conn, employee_id)
    finally:
        conn.close()


def get_all_employee_balances(
    include_inactive: bool = False,
    db_path: Path | str | None = None,
) -> list[dict[str, Any]]:
    conn = _connect(db_path)
    try:
        sql = "SELECT * FROM employees"
        if not include_inactive:
            sql += " WHERE active = 1"
        sql += " ORDER BY active DESC, full_name COLLATE NOCASE ASC"
        emps = conn.execute(sql).fetchall()

        ot_rows = conn.execute(
            """
            SELECT employee_id, category, COALESCE(SUM(amount), 0.0) AS total
            FROM overtime_entries
            GROUP BY employee_id, category
            """
        ).fetchall()
        ot_map: dict[tuple[int, str], float] = {
            (r["employee_id"], r["category"]): round(float(r["total"]), 2) for r in ot_rows
        }

        req_rows = conn.execute(
            """
            SELECT employee_id, category, status, COALESCE(SUM(amount), 0.0) AS total
            FROM compensation_requests
            WHERE status IN ('aprobado', 'pendiente')
            GROUP BY employee_id, category, status
            """
        ).fetchall()
        req_map: dict[tuple[int, str, str], float] = {
            (r["employee_id"], r["category"], r["status"]): round(float(r["total"]), 2) for r in req_rows
        }

        summary: list[dict[str, Any]] = []
        for emp in emps:
            eid = emp["id"]
            row: dict[str, Any] = {
                "employee_id": eid,
                "full_name": emp["full_name"],
                "first_name": emp["first_name"],
                "last_name": emp["last_name"],
                "email": emp["email"],
                "department": emp["department"],
                "role_title": emp["role_title"],
                "active": bool(emp["active"]),
            }
            for cat in ALL_CATEGORIES:
                earned = ot_map.get((eid, cat), 0.0)
                approved = req_map.get((eid, cat, STATUS_APROBADO), 0.0)
                pending = req_map.get((eid, cat, STATUS_PENDIENTE), 0.0)
                committed = round(approved + pending, 2)
                available = round(earned - committed, 2)
                row[f"{cat}_earned"] = earned
                row[f"{cat}_approved"] = approved
                row[f"{cat}_pending"] = pending
                row[f"{cat}_committed"] = committed
                row[f"{cat}_available"] = available
            summary.append(row)
        return summary
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Registro de tiempo extra (protegido con usuario y contraseña)
# ---------------------------------------------------------------------------

def register_overtime_entries(
    employee_id: int,
    category: str,
    work_dates: Iterable[date | str],
    *,
    amount: float | None = None,
    start_time: str | None = None,
    end_time: str | None = None,
    reason: str = "",
    recorded_by: str = DEFAULT_AUTH_USERNAME,
    db_path: Path | str | None = None,
) -> list[int]:
    dates_list = [parse_iso_date(d) for d in work_dates]
    if not dates_list:
        raise DomainError("Debe seleccionar al menos una fecha.")
    if len(set(dates_list)) != len(dates_list):
        raise DomainError("Hay fechas duplicadas en el registro.")

    if category not in ALL_CATEGORIES:
        raise DomainError(f"Categoría inválida: {category}")

    clean_start: str | None = None
    clean_end: str | None = None
    final_amount: float

    if category == CATEGORY_HORAS:
        if start_time and end_time:
            s_min = parse_hhmm(start_time)
            e_min = parse_hhmm(end_time)
            if s_min >= e_min:
                raise DomainError("La hora de fin debe ser posterior a la hora de inicio.")
            clean_start = format_hhmm(s_min)
            clean_end = format_hhmm(e_min)
            final_amount = round((e_min - s_min) / 60.0, 2)
        else:
            if amount is None or float(amount) <= 0:
                raise DomainError("Debe indicar una cantidad de horas mayor a 0.")
            final_amount = round(float(amount), 2)
            if final_amount > 24:
                raise DomainError("La cantidad de horas por fecha no puede superar 24.")
    else:
        for d in dates_list:
            _validate_category_date(category, d)
        final_amount = 1.0

    clean_reason = (reason or "").strip()

    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        emp = conn.execute("SELECT * FROM employees WHERE id = ?", (employee_id,)).fetchone()
        if not emp:
            raise DomainError("Empleado no encontrado.")
        if emp["active"] != 1:
            raise DomainError("No se puede registrar tiempo extra a un empleado retirado/inactivo.")

        created_ids: list[int] = []
        now_ts = _now_iso()

        for d in sorted(dates_list):
            d_str = d.isoformat()
            if category in FULL_DAY_CATEGORIES:
                dup = conn.execute(
                    """
                    SELECT id FROM overtime_entries
                    WHERE employee_id = ? AND work_date = ? AND category = ?
                    """,
                    (employee_id, d_str, category),
                ).fetchone()
                if dup:
                    raise DomainError(
                        f"{emp['full_name']} ya tiene un registro de '{CATEGORY_LABELS[category]}' en la fecha {d_str}."
                    )
            elif clean_start and clean_end:
                existing_hours = conn.execute(
                    """
                    SELECT start_time, end_time FROM overtime_entries
                    WHERE employee_id = ? AND work_date = ? AND category = 'horas'
                      AND start_time IS NOT NULL AND end_time IS NOT NULL
                    """,
                    (employee_id, d_str),
                ).fetchall()
                for ex in existing_hours:
                    if _times_overlap(clean_start, clean_end, ex["start_time"], ex["end_time"]):
                        raise DomainError(
                            f"{emp['full_name']} ya tiene horas extra registradas de {ex['start_time']} a "
                            f"{ex['end_time']} el {d_str}."
                        )

            cur = conn.execute(
                """
                INSERT INTO overtime_entries
                    (employee_id, category, work_date, start_time, end_time, amount, reason, recorded_by, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (employee_id, category, d_str, clean_start, clean_end, final_amount, clean_reason, recorded_by, now_ts),
            )
            created_ids.append(int(cur.lastrowid))

        fechas_txt = ", ".join(sorted(d.isoformat() for d in dates_list))
        horario_txt = f" ({clean_start}-{clean_end})" if clean_start and clean_end else ""
        _log_audit(
            conn,
            recorded_by,
            "registrar_tiempo_extra",
            f"{emp['full_name']} | {CATEGORY_LABELS[category]} | {final_amount:g}{horario_txt} | "
            f"Fechas: {fechas_txt} | {clean_reason or 'Sin observación'}",
        )
        conn.execute("COMMIT")
        return created_ids
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


def list_overtime_entries(
    employee_id: int | None = None,
    category: str | None = None,
    date_from: date | str | None = None,
    date_to: date | str | None = None,
    db_path: Path | str | None = None,
) -> list[dict[str, Any]]:
    clauses: list[str] = []
    params: list[Any] = []
    if employee_id is not None:
        clauses.append("o.employee_id = ?")
        params.append(employee_id)
    if category is not None:
        clauses.append("o.category = ?")
        params.append(category)
    if date_from is not None:
        clauses.append("o.work_date >= ?")
        params.append(parse_iso_date(date_from).isoformat())
    if date_to is not None:
        clauses.append("o.work_date <= ?")
        params.append(parse_iso_date(date_to).isoformat())

    where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    conn = _connect(db_path)
    try:
        rows = conn.execute(
            f"""
            SELECT o.*, e.full_name AS employee_name, e.department AS department, e.active AS employee_active
            FROM overtime_entries o
            JOIN employees e ON e.id = o.employee_id
            {where_sql}
            ORDER BY o.work_date DESC, o.id DESC
            """,
            params,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def delete_overtime_entry(
    entry_id: int,
    actor: str = DEFAULT_AUTH_USERNAME,
    db_path: Path | str | None = None,
) -> None:
    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        entry = conn.execute(
            """
            SELECT o.*, e.full_name AS employee_name
            FROM overtime_entries o
            JOIN employees e ON e.id = o.employee_id
            WHERE o.id = ?
            """,
            (entry_id,),
        ).fetchone()
        if not entry:
            raise DomainError("Registro de tiempo extra no encontrado.")

        balances = _get_balances_conn(conn, entry["employee_id"])
        cat = entry["category"]
        new_available = round(balances[cat]["available"] - float(entry["amount"]), 2)
        if new_available < -1e-9:
            raise DomainError(
                f"No se puede eliminar este registro porque {entry['employee_name']} ya tiene "
                f"comprometido o aprobado ese saldo en '{CATEGORY_LABELS[cat]}'. "
                "Rechace o cancele primero las compensaciones correspondientes."
            )

        conn.execute("DELETE FROM overtime_entries WHERE id = ?", (entry_id,))
        _log_audit(
            conn,
            actor,
            "eliminar_tiempo_extra",
            f"Eliminado registro #{entry_id}: {entry['employee_name']} | {CATEGORY_LABELS[cat]} | "
            f"{entry['amount']:g} | Fecha {entry['work_date']}",
        )
        conn.execute("COMMIT")
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Solicitudes de compensación y bloqueo global de horarios (sin contraseña)
# ---------------------------------------------------------------------------

def get_blocks_for_date(req_date: date | str, db_path: Path | str | None = None) -> list[dict[str, Any]]:
    d_str = parse_iso_date(req_date).isoformat()
    conn = _connect(db_path)
    try:
        rows = conn.execute(
            """
            SELECT c.*, e.full_name AS employee_name, e.department AS department
            FROM compensation_requests c
            JOIN employees e ON e.id = c.employee_id
            WHERE c.req_date = ? AND c.status IN ('pendiente', 'aprobado')
            ORDER BY COALESCE(c.start_time, '00:00') ASC, c.id ASC
            """,
            (d_str,),
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def create_compensation_requests(
    employee_id: int,
    category: str,
    req_dates: Iterable[date | str],
    *,
    start_time: str | None = None,
    end_time: str | None = None,
    notes: str = "",
    db_path: Path | str | None = None,
) -> list[int]:
    dates_list = [parse_iso_date(d) for d in req_dates]
    if not dates_list:
        raise DomainError("Debe seleccionar al menos una fecha para la compensación.")
    if len(set(dates_list)) != len(dates_list):
        raise DomainError("Hay fechas duplicadas en la solicitud.")

    if category not in ALL_CATEGORIES:
        raise DomainError(f"Categoría inválida: {category}")

    clean_start: str | None = None
    clean_end: str | None = None
    per_date_amount: float

    if category == CATEGORY_HORAS:
        if len(dates_list) != 1:
            raise DomainError("Las compensaciones por horas se solicitan una fecha a la vez.")
        if not start_time or not end_time:
            raise DomainError("Debe indicar la hora de inicio y la hora de fin.")
        s_min = parse_hhmm(start_time)
        e_min = parse_hhmm(end_time)
        if s_min >= e_min:
            raise DomainError("La hora de fin debe ser posterior a la hora de inicio.")
        clean_start = format_hhmm(s_min)
        clean_end = format_hhmm(e_min)
        per_date_amount = round((e_min - s_min) / 60.0, 2)
    else:
        for d in dates_list:
            _validate_category_date(category, d)
        per_date_amount = 1.0

    total_needed = round(per_date_amount * len(dates_list), 2)
    clean_notes = (notes or "").strip()

    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        emp = conn.execute("SELECT * FROM employees WHERE id = ?", (employee_id,)).fetchone()
        if not emp:
            raise DomainError("Empleado no encontrado.")
        if emp["active"] != 1:
            raise DomainError("Este empleado está retirado/inactivo y no puede crear solicitudes.")

        balances = _get_balances_conn(conn, employee_id)
        available = balances[category]["available"]
        if total_needed > available + 1e-9:
            unit = "h" if category == CATEGORY_HORAS else "día(s)"
            raise DomainError(
                f"Saldo insuficiente en '{CATEGORY_LABELS[category]}'. "
                f"Solicitado: {total_needed:g} {unit} | Disponible: {available:g} {unit}."
            )

        for d in sorted(dates_list):
            d_str = d.isoformat()
            existing_blocks = conn.execute(
                """
                SELECT c.*, e.full_name AS employee_name
                FROM compensation_requests c
                JOIN employees e ON e.id = c.employee_id
                WHERE c.req_date = ? AND c.status IN ('pendiente', 'aprobado')
                """,
                (d_str,),
            ).fetchall()
            for blk in existing_blocks:
                if _ranges_conflict(
                    category,
                    clean_start,
                    clean_end,
                    blk["category"],
                    blk["start_time"],
                    blk["end_time"],
                ):
                    estado_txt = STATUS_LABELS.get(blk["status"], blk["status"])
                    if blk["category"] in FULL_DAY_CATEGORIES:
                        detalle_blk = f"día completo ({CATEGORY_SHORT_LABELS[blk['category']]})"
                    else:
                        detalle_blk = f"{blk['start_time']} a {blk['end_time']}"
                    raise DomainError(
                        f"El horario del {d_str} ya está bloqueado por {blk['employee_name']} "
                        f"({detalle_blk} — estado: {estado_txt}). Elija otro horario o fecha."
                    )

        now_ts = _now_iso()
        created_ids: list[int] = []
        for d in sorted(dates_list):
            cur = conn.execute(
                """
                INSERT INTO compensation_requests
                    (employee_id, category, req_date, start_time, end_time, amount, notes, status, created_at)
                VALUES (?, ?, ?, ?, ?, ?, ?, 'pendiente', ?)
                """,
                (
                    employee_id,
                    category,
                    d.isoformat(),
                    clean_start,
                    clean_end,
                    per_date_amount,
                    clean_notes,
                    now_ts,
                ),
            )
            created_ids.append(int(cur.lastrowid))

        fechas_txt = ", ".join(sorted(d.isoformat() for d in dates_list))
        horario_txt = f" ({clean_start}-{clean_end})" if clean_start and clean_end else ""
        _log_audit(
            conn,
            "trabajador",
            "solicitar_compensacion",
            f"{emp['full_name']} | {CATEGORY_LABELS[category]} | {total_needed:g}{horario_txt} | Fechas: {fechas_txt}",
        )
        conn.execute("COMMIT")
        return created_ids
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


def list_compensation_requests(
    employee_id: int | None = None,
    status: str | None = None,
    statuses: Iterable[str] | None = None,
    category: str | None = None,
    date_from: date | str | None = None,
    date_to: date | str | None = None,
    db_path: Path | str | None = None,
) -> list[dict[str, Any]]:
    clauses: list[str] = []
    params: list[Any] = []
    if employee_id is not None:
        clauses.append("c.employee_id = ?")
        params.append(employee_id)
    if status is not None:
        clauses.append("c.status = ?")
        params.append(status)
    if statuses is not None:
        st_list = list(statuses)
        if not st_list:
            return []
        placeholders = ",".join("?" for _ in st_list)
        clauses.append(f"c.status IN ({placeholders})")
        params.extend(st_list)
    if category is not None:
        clauses.append("c.category = ?")
        params.append(category)
    if date_from is not None:
        clauses.append("c.req_date >= ?")
        params.append(parse_iso_date(date_from).isoformat())
    if date_to is not None:
        clauses.append("c.req_date <= ?")
        params.append(parse_iso_date(date_to).isoformat())

    where_sql = ("WHERE " + " AND ".join(clauses)) if clauses else ""
    conn = _connect(db_path)
    try:
        rows = conn.execute(
            f"""
            SELECT c.*, e.full_name AS employee_name, e.department AS department, e.active AS employee_active
            FROM compensation_requests c
            JOIN employees e ON e.id = c.employee_id
            {where_sql}
            ORDER BY c.req_date ASC, COALESCE(c.start_time, '00:00') ASC, c.id DESC
            """,
            params,
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def decide_compensation_request(
    request_id: int,
    new_status: str,
    actor: str = DEFAULT_AUTH_USERNAME,
    decision_note: str = "",
    db_path: Path | str | None = None,
) -> None:
    if new_status not in (STATUS_APROBADO, STATUS_RECHAZADO, STATUS_CANCELADO):
        raise DomainError("Estado de decisión inválido.")

    conn = _connect(db_path, transactional=True)
    try:
        conn.execute("BEGIN IMMEDIATE")
        req = conn.execute(
            """
            SELECT c.*, e.full_name AS employee_name
            FROM compensation_requests c
            JOIN employees e ON e.id = c.employee_id
            WHERE c.id = ?
            """,
            (request_id,),
        ).fetchone()
        if not req:
            raise DomainError("Solicitud no encontrada.")

        current = req["status"]
        if new_status in (STATUS_APROBADO, STATUS_RECHAZADO) and current != STATUS_PENDIENTE:
            raise DomainError(
                f"Solo se pueden aprobar o rechazar solicitudes en estado 'Pendiente' "
                f"(actual: '{STATUS_LABELS.get(current, current)}')."
            )
        if new_status == STATUS_CANCELADO and current not in (STATUS_PENDIENTE, STATUS_APROBADO):
            raise DomainError("Esta solicitud ya está rechazada o cancelada.")

        note = (decision_note or "").strip()
        conn.execute(
            """
            UPDATE compensation_requests
            SET status = ?, decided_at = ?, decided_by = ?, decision_note = ?
            WHERE id = ?
            """,
            (new_status, _now_iso(), actor, note, request_id),
        )
        _log_audit(
            conn,
            actor,
            f"solicitud_{new_status}",
            f"Solicitud #{request_id} ({req['employee_name']}, {req['req_date']}, "
            f"{CATEGORY_SHORT_LABELS[req['category']]}) -> {STATUS_LABELS[new_status]}. "
            f"{note or 'Sin nota'}",
        )
        conn.execute("COMMIT")
    except Exception:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()


def get_compensation_notification_context(
    request_id: int,
    db_path: Path | str | None = None,
) -> dict[str, Any] | None:
    """Obtiene los datos de una solicitud y los correos de almaceneros para notificar."""
    conn = _connect(db_path)
    try:
        row = conn.execute(
            """
            SELECT c.*,
                   e.full_name AS employee_name,
                   e.email AS employee_email,
                   e.role_title AS employee_role,
                   e.department AS employee_department
            FROM compensation_requests c
            JOIN employees e ON e.id = c.employee_id
            WHERE c.id = ?
            """,
            (request_id,),
        ).fetchone()
        if not row:
            return None

        almacenero_rows = conn.execute(
            """
            SELECT email
            FROM employees
            WHERE active = 1
              AND LOWER(TRIM(role_title)) = 'almacenero'
              AND TRIM(email) != ''
            ORDER BY full_name ASC
            """
        ).fetchall()

        ctx = dict(row)
        ctx["almacenero_emails"] = [r["email"].strip().lower() for r in almacenero_rows]
        return ctx
    finally:
        conn.close()


# ---------------------------------------------------------------------------
# Auditoría y utilidades de respaldo
# ---------------------------------------------------------------------------

def list_audit_log(limit: int = 100, db_path: Path | str | None = None) -> list[dict[str, Any]]:
    conn = _connect(db_path)
    try:
        rows = conn.execute(
            "SELECT * FROM audit_log ORDER BY id DESC LIMIT ?", (int(limit),)
        ).fetchall()
        return [dict(r) for r in rows]
    finally:
        conn.close()


def read_db_backup_bytes(db_path: Path | str | None = None) -> bytes:
    """Genera una copia consistente de la base de datos SQLite en memoria y la devuelve en bytes."""
    import tempfile

    src = _connect(db_path)
    with tempfile.NamedTemporaryFile(suffix=".db", delete=False) as tmp:
        tmp_path = Path(tmp.name)
    try:
        dst = sqlite3.connect(str(tmp_path))
        try:
            src.backup(dst)
        finally:
            dst.close()
        return tmp_path.read_bytes()
    finally:
        src.close()
        if tmp_path.exists():
            tmp_path.unlink(missing_ok=True)
