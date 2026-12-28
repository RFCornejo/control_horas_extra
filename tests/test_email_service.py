"""Pruebas unitarias para las notificaciones por correo al aprobar compensaciones."""

from __future__ import annotations

import sys
import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

APP_DIR = Path(__file__).resolve().parent.parent
if str(APP_DIR) not in sys.path:
    sys.path.insert(0, str(APP_DIR))

import db  # noqa: E402
import email_service  # noqa: E402


class TestEmailService(unittest.TestCase):
    def setUp(self) -> None:
        self.tmpdir = tempfile.TemporaryDirectory()
        self.db_path = Path(self.tmpdir.name) / "test_email.db"
        db.init_db(self.db_path)

        # Dos almaceneros activos, uno inactivo y un asesor
        self.alm1 = db.add_employee(
            first_name="Juan",
            last_name="Perez",
            email="jperez@mitsuiautomotriz.com",
            department="Almacén",
            role_title="Almacenero",
            db_path=self.db_path,
        )
        self.alm2 = db.add_employee(
            first_name="Carlos",
            last_name="Gomez",
            email="cgomez@mitsuiautomotriz.com",
            department="Almacén",
            role_title="Almacenero",
            db_path=self.db_path,
        )
        self.alm_inactive = db.add_employee(
            first_name="Pedro",
            last_name="Inactivo",
            email="pinactivo@mitsuiautomotriz.com",
            department="Almacén",
            role_title="Almacenero",
            db_path=self.db_path,
        )
        db.deactivate_employee(self.alm_inactive, db_path=self.db_path)

        self.asesor = db.add_employee(
            first_name="Ana",
            last_name="Torres",
            email="atorres@mitsuiautomotriz.com",
            department="Ventas",
            role_title="Asesor",
            db_path=self.db_path,
        )

        # Saldo para ambos
        db.register_overtime_entries(
            employee_id=self.alm1,
            category=db.CATEGORY_HORAS,
            work_dates=[date(2026, 12, 20)],
            start_time="17:00",
            end_time="21:00",
            db_path=self.db_path,
        )
        db.register_overtime_entries(
            employee_id=self.alm1,
            category=db.CATEGORY_DIA_REGULAR,
            work_dates=[date(2026, 12, 21)],
            db_path=self.db_path,
        )
        db.register_overtime_entries(
            employee_id=self.asesor,
            category=db.CATEGORY_HORAS,
            work_dates=[date(2026, 12, 20)],
            start_time="17:00",
            end_time="20:00",
            db_path=self.db_path,
        )

    def tearDown(self) -> None:
        self.tmpdir.cleanup()

    def test_almacenero_hours_approval_email_payload(self) -> None:
        req_ids = db.create_compensation_requests(
            employee_id=self.alm1,
            category=db.CATEGORY_HORAS,
            req_dates=["2026-12-28"],
            start_time="08:00",
            end_time="10:00",
            notes="Trámite personal",
            db_path=self.db_path,
        )
        db.decide_compensation_request(
            req_ids[0],
            db.STATUS_APROBADO,
            actor="rfuentes",
            decision_note="Aprobado sin inconvenientes",
            db_path=self.db_path,
        )

        with patch("email_service.send_email", return_value=(True, "OK")) as mock_send:
            ok, msg = email_service.notify_compensation_approved(req_ids[0], db_path=self.db_path)

        self.assertTrue(ok)
        self.assertIn("lcruz@mitsuiautomotriz.com", msg)
        mock_send.assert_called_once()
        kwargs = mock_send.call_args.kwargs
        self.assertEqual(
            kwargs["to_addrs"],
            ["lcruz@mitsuiautomotriz.com", "lvelasco@mitsuiautomotriz.com"],
        )
        self.assertEqual(
            kwargs["cc_addrs"],
            ["cgomez@mitsuiautomotriz.com", "jperez@mitsuiautomotriz.com"],
        )
        self.assertEqual(kwargs["subject"], "Solicitud de Horas - Juan Perez")
        self.assertIn("08:00 – 10:00 (2.00 h)", kwargs["body_text"])
        self.assertIn("Trámite personal", kwargs["body_text"])
        self.assertIn("Aprobado sin inconvenientes", kwargs["body_text"])
        self.assertIn("rfuentes", kwargs["body_text"])

    def test_almacenero_day_approval_subject(self) -> None:
        req_ids = db.create_compensation_requests(
            employee_id=self.alm1,
            category=db.CATEGORY_DIA_REGULAR,
            req_dates=["2026-12-29"],
            notes="Descanso",
            db_path=self.db_path,
        )
        db.decide_compensation_request(
            req_ids[0],
            db.STATUS_APROBADO,
            actor="rfuentes",
            db_path=self.db_path,
        )
        ctx = db.get_compensation_notification_context(req_ids[0], db_path=self.db_path)
        payload = email_service.build_approval_email(ctx, db.get_config(self.db_path))
        self.assertEqual(payload["subject"], "Solicitud de Día - Juan Perez")
        self.assertIn("Día completo", payload["body_text"])

    def test_non_almacenero_does_not_cc_almaceneros(self) -> None:
        req_ids = db.create_compensation_requests(
            employee_id=self.asesor,
            category=db.CATEGORY_HORAS,
            req_dates=["2026-12-30"],
            start_time="15:00",
            end_time="17:00",
            db_path=self.db_path,
        )
        db.decide_compensation_request(
            req_ids[0],
            db.STATUS_APROBADO,
            actor="rfuentes",
            db_path=self.db_path,
        )
        ctx = db.get_compensation_notification_context(req_ids[0], db_path=self.db_path)
        payload = email_service.build_approval_email(ctx, db.get_config(self.db_path))
        self.assertEqual(payload["cc_addrs"], ["atorres@mitsuiautomotriz.com"])
        self.assertEqual(payload["subject"], "Solicitud de Horas - Ana Torres")

    def test_update_email_settings_validation(self) -> None:
        with self.assertRaises(db.DomainError):
            db.update_email_settings(
                email_enabled=True,
                email_mode="smtp",
                email_to="lcruz@mitsuiautomotriz.com",
                smtp_host="smtp.office365.com",
                smtp_port=587,
                smtp_user="",
                smtp_password="",
                db_path=self.db_path,
            )

        db.update_email_settings(
            email_enabled=True,
            email_mode="smtp",
            email_to="lcruz@mitsuiautomotriz.com; lvelasco@mitsuiautomotriz.com",
            smtp_host="smtp.office365.com",
            smtp_port=587,
            smtp_user="notificaciones@mitsuiautomotriz.com",
            smtp_password="secret",
            smtp_use_tls=True,
            db_path=self.db_path,
        )
        cfg = db.get_config(self.db_path)
        self.assertEqual(cfg["email_mode"], "smtp")
        self.assertEqual(cfg["email_to"], "lcruz@mitsuiautomotriz.com, lvelasco@mitsuiautomotriz.com")
        self.assertEqual(cfg["smtp_user"], "notificaciones@mitsuiautomotriz.com")


if __name__ == "__main__":
    unittest.main()
