"""Pruebas unitarias de reglas de negocio, bloqueos y credenciales para control_horas_extra."""

from __future__ import annotations

import io
import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path

from openpyxl import load_workbook

APP_DIR = Path(__file__).resolve().parent.parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

import db  # noqa: E402
from utils import build_month_calendar_html, generate_excel_report  # noqa: E402


class TestControlHorasExtraDB(unittest.TestCase):
    def setUp(self) -> None:
        self.tmpdir = tempfile.TemporaryDirectory()
        self.db_path = Path(self.tmpdir.name) / "test.db"
        db.init_db(self.db_path)

    def tearDown(self) -> None:
        self.tmpdir.cleanup()

    def test_default_credentials_and_update(self) -> None:
        self.assertTrue(db.verify_credentials("rfuentes", "Brandy20262026$$$$", self.db_path))
        self.assertTrue(db.verify_credentials("RFUENTES", "Brandy20262026$$$$", self.db_path))
        self.assertFalse(db.verify_credentials("otro", "Brandy20262026$$$$", self.db_path))
        self.assertFalse(db.verify_credentials("rfuentes", "clave_mal", self.db_path))

        db.update_credentials("rfuentes2", "NuevaClave2026!", actor="rfuentes", db_path=self.db_path)
        self.assertFalse(db.verify_credentials("rfuentes", "Brandy20262026$$$$", self.db_path))
        self.assertTrue(db.verify_credentials("rfuentes2", "NuevaClave2026!", self.db_path))

    def test_separate_buckets_and_weekday_saturday_validation(self) -> None:
        emp = db.add_employee("Carlos Pérez", "Taller", "Técnico", db_path=self.db_path)

        mon = date(2026, 12, 21)
        tue = date(2026, 12, 22)
        sat = date(2026, 12, 26)
        sun = date(2026, 12, 27)

        with self.assertRaises(db.DomainError):
            db.register_overtime_entries(emp, db.CATEGORY_DIA_REGULAR, [sat], db_path=self.db_path)
        with self.assertRaises(db.DomainError):
            db.register_overtime_entries(emp, db.CATEGORY_DIA_REGULAR, [sun], db_path=self.db_path)
        with self.assertRaises(db.DomainError):
            db.register_overtime_entries(emp, db.CATEGORY_DIA_SABADO, [mon], db_path=self.db_path)

        db.register_overtime_entries(
            emp, db.CATEGORY_HORAS, [mon], start_time="17:00", end_time="21:00", db_path=self.db_path
        )
        db.register_overtime_entries(emp, db.CATEGORY_DIA_REGULAR, [tue], db_path=self.db_path)

        with self.assertRaises(db.DomainError):
            db.create_compensation_requests(emp, db.CATEGORY_DIA_SABADO, [sat], db_path=self.db_path)

        with self.assertRaises(db.DomainError):
            db.create_compensation_requests(
                emp, db.CATEGORY_DIA_REGULAR, [date(2026, 12, 28), date(2026, 12, 29)], db_path=self.db_path
            )

        db.register_overtime_entries(emp, db.CATEGORY_DIA_SABADO, [sat], db_path=self.db_path)
        bal = db.get_employee_balances(emp, db_path=self.db_path)
        self.assertEqual(bal[db.CATEGORY_HORAS]["available"], 4.0)
        self.assertEqual(bal[db.CATEGORY_DIA_REGULAR]["available"], 1.0)
        self.assertEqual(bal[db.CATEGORY_DIA_SABADO]["available"], 1.0)

        with self.assertRaises(db.DomainError):
            db.create_compensation_requests(emp, db.CATEGORY_DIA_SABADO, [date(2026, 12, 28)], db_path=self.db_path)

    def test_global_slot_locking_and_release_flow(self) -> None:
        e1 = db.add_employee("Ana López", "Ventas", db_path=self.db_path)
        e2 = db.add_employee("Luis Gómez", "Ventas", db_path=self.db_path)

        mon = date(2026, 12, 28)
        tue = date(2026, 12, 29)
        sat_work = date(2026, 12, 19)
        sat_next = date(2026, 12, 26)

        db.register_overtime_entries(e1, db.CATEGORY_HORAS, [date(2026, 12, 14)], amount=5.0, db_path=self.db_path)
        db.register_overtime_entries(e2, db.CATEGORY_HORAS, [date(2026, 12, 14)], amount=5.0, db_path=self.db_path)
        db.register_overtime_entries(e1, db.CATEGORY_DIA_REGULAR, [date(2026, 12, 15)], db_path=self.db_path)
        db.register_overtime_entries(e2, db.CATEGORY_DIA_REGULAR, [date(2026, 12, 15)], db_path=self.db_path)
        db.register_overtime_entries(e1, db.CATEGORY_DIA_SABADO, [sat_work], db_path=self.db_path)
        db.register_overtime_entries(e2, db.CATEGORY_DIA_SABADO, [sat_work], db_path=self.db_path)

        req1 = db.create_compensation_requests(
            e1, db.CATEGORY_HORAS, [mon], start_time="09:00", end_time="12:00", db_path=self.db_path
        )[0]

        with self.assertRaises(db.DomainError):
            db.create_compensation_requests(
                e2, db.CATEGORY_HORAS, [mon], start_time="11:00", end_time="14:00", db_path=self.db_path
            )
        with self.assertRaises(db.DomainError):
            db.create_compensation_requests(e2, db.CATEGORY_DIA_REGULAR, [mon], db_path=self.db_path)

        req2 = db.create_compensation_requests(
            e2, db.CATEGORY_HORAS, [mon], start_time="12:00", end_time="15:00", db_path=self.db_path
        )[0]
        self.assertNotEqual(req1, req2)

        db.decide_compensation_request(
            req1, db.STATUS_RECHAZADO, actor="rfuentes", decision_note="Sin cobertura", db_path=self.db_path
        )
        self.assertEqual(db.get_employee_balances(e1, db_path=self.db_path)[db.CATEGORY_HORAS]["available"], 5.0)

        db.create_compensation_requests(
            e2, db.CATEGORY_HORAS, [mon], start_time="09:00", end_time="11:00", db_path=self.db_path
        )

        db.decide_compensation_request(req2, db.STATUS_APROBADO, actor="rfuentes", db_path=self.db_path)
        with self.assertRaises(db.DomainError):
            db.decide_compensation_request(req2, db.STATUS_APROBADO, actor="rfuentes", db_path=self.db_path)

        ot_e2 = db.list_overtime_entries(employee_id=e2, category=db.CATEGORY_HORAS, db_path=self.db_path)[0]
        with self.assertRaises(db.DomainError):
            db.delete_overtime_entry(ot_e2["id"], db_path=self.db_path)

        db.create_compensation_requests(e1, db.CATEGORY_DIA_REGULAR, [tue], db_path=self.db_path)
        with self.assertRaises(db.DomainError):
            db.create_compensation_requests(
                e2, db.CATEGORY_HORAS, [tue], start_time="10:00", end_time="11:00", db_path=self.db_path
            )

        sat_req = db.create_compensation_requests(e1, db.CATEGORY_DIA_SABADO, [sat_next], db_path=self.db_path)[0]
        with self.assertRaises(db.DomainError):
            db.create_compensation_requests(e2, db.CATEGORY_DIA_SABADO, [sat_next], db_path=self.db_path)
        db.decide_compensation_request(sat_req, db.STATUS_CANCELADO, actor="rfuentes", db_path=self.db_path)
        db.create_compensation_requests(e2, db.CATEGORY_DIA_SABADO, [sat_next], db_path=self.db_path)

    def test_employee_lifecycle_and_exports(self) -> None:
        self.assertEqual(
            db.generate_corporate_email("Rodrigo", "Fuentes Cornejo"),
            "rfuentes@mitsuiautomotriz.com",
        )
        self.assertEqual(
            db.generate_corporate_email("Ángel José", "Pérez López"),
            "aperez@mitsuiautomotriz.com",
        )

        e1 = db.add_employee(
            first_name="Rodrigo",
            last_name="Fuentes Cornejo",
            department="Departamento de Repuestos",
            role_title="Administrativo",
            db_path=self.db_path,
        )
        emp1 = db.get_employee(e1, db_path=self.db_path)
        self.assertEqual(emp1["full_name"], "Rodrigo Fuentes Cornejo")
        self.assertEqual(emp1["email"], "rfuentes@mitsuiautomotriz.com")

        # Correo editable después de guardar
        db.update_employee(
            e1,
            first_name="Rodrigo",
            last_name="Fuentes Cornejo",
            email="rodrigo.fuentes@mitsuiautomotriz.com",
            department="Departamento de Repuestos",
            role_title="Asesor",
            db_path=self.db_path,
        )
        self.assertEqual(
            db.get_employee(e1, db_path=self.db_path)["email"],
            "rodrigo.fuentes@mitsuiautomotriz.com",
        )

        e2 = db.add_employee("Jorge Ruiz", "Departamento de Repuestos", "Almacenero", db_path=self.db_path)

        with self.assertRaises(db.DomainError):
            db.add_employee("rodrigo fuentes cornejo", db_path=self.db_path)

        db.register_overtime_entries(e1, db.CATEGORY_HORAS, [date(2026, 12, 18)], amount=3.0, db_path=self.db_path)
        summary = db.get_employee_summary_for_removal(e1, db_path=self.db_path)
        self.assertFalse(summary["can_delete_permanently"])
        with self.assertRaises(db.DomainError):
            db.delete_employee_permanently(e1, db_path=self.db_path)

        db.deactivate_employee(e1, db_path=self.db_path)
        self.assertEqual(len(db.list_employees(include_inactive=False, db_path=self.db_path)), 1)
        with self.assertRaises(db.DomainError):
            db.register_overtime_entries(e1, db.CATEGORY_HORAS, [date(2026, 12, 21)], amount=1.0, db_path=self.db_path)
        db.reactivate_employee(e1, db_path=self.db_path)
        self.assertEqual(len(db.list_employees(include_inactive=False, db_path=self.db_path)), 2)

        self.assertTrue(db.get_employee_summary_for_removal(e2, db_path=self.db_path)["can_delete_permanently"])
        db.delete_employee_permanently(e2, db_path=self.db_path)

        cal_html = build_month_calendar_html(2026, 12, db.list_compensation_requests(db_path=self.db_path))
        self.assertIn("cal-grid", cal_html)

        xlsx = generate_excel_report(
            db.get_all_employee_balances(include_inactive=True, db_path=self.db_path),
            db.list_overtime_entries(db_path=self.db_path),
            db.list_compensation_requests(db_path=self.db_path),
            db.list_employees(include_inactive=True, db_path=self.db_path),
            org_name="Taller Demo",
        )
        wb = load_workbook(io.BytesIO(xlsx))
        self.assertEqual(wb.sheetnames, ["Saldos", "Tiempo_Extra", "Compensaciones", "Empleados"])

        bak = db.read_db_backup_bytes(self.db_path)
        self.assertTrue(bak.startswith(b"SQLite format 3"))


if __name__ == "__main__":
    unittest.main()
