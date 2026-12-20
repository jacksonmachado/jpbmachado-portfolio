"""Integration tests for the local accounts-receivable workflows.

Run with: python -m unittest discover -s tests -v
"""

from __future__ import annotations

import io
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

import pandas as pd
from openpyxl import load_workbook

import Cobranca as core


TODAY = date.today()
COLUMNS = {
    "customer": "Cliente",
    "invoice": "Duplicata",
    "due": "Vencimento",
    "amount": "Valor",
}


class CobrançaTestCase(unittest.TestCase):
    def setUp(self) -> None:
        # Keep fixtures under the workspace so they are writable in sandboxed Windows runs.
        self.temp = tempfile.TemporaryDirectory(dir=Path(__file__).resolve().parents[1])
        self.root = Path(self.temp.name)
        self.db = self.root / "cobranca.sqlite3"
        core.initialize(self.db)

    def tearDown(self) -> None:
        self.temp.cleanup()

    def import_rows(
        self,
        rows: list[tuple[str, str, date, float]],
        *,
        import_date: date = TODAY,
        file_hash: str | None = None,
        filename: str = "extrato.xlsx",
    ) -> dict:
        frame = pd.DataFrame(rows, columns=["Cliente", "Duplicata", "Vencimento", "Valor"])
        return core.import_statement(
            frame,
            COLUMNS,
            filename,
            import_date=import_date,
            db_path=self.db,
            file_hash=file_hash,
        )

    def seed_invoice(
        self,
        invoice: str = "DUP-001",
        customer: str = "Cliente A",
        amount: float = 1000,
        days_overdue: int = 20,
    ) -> None:
        self.import_rows([(customer, invoice, TODAY - timedelta(days=days_overdue), amount)])

    def invoice_row(self, invoice: str = "DUP-001") -> dict:
        with core.connect(self.db) as db:
            row = db.execute("SELECT * FROM invoices WHERE invoice_number=?", (invoice,)).fetchone()
        self.assertIsNotNone(row)
        return dict(row)

    def set_invoice_status(self, invoice: str, status: str) -> None:
        with core.connect(self.db) as db:
            db.execute("UPDATE invoices SET status=? WHERE invoice_number=?", (status, invoice))


class ImportAndReconciliationTests(CobrançaTestCase):
    def test_import_adds_records_and_same_file_is_idempotent(self) -> None:
        rows = [("Cliente A", "DUP-001", TODAY - timedelta(days=2), 1234.56)]
        result = self.import_rows(rows, file_hash="same-file")
        repeated = self.import_rows(rows, file_hash="same-file")

        self.assertEqual(result["added"], 1)
        self.assertFalse(result["duplicate"])
        self.assertTrue(repeated["duplicate"])
        self.assertEqual(self.invoice_row()["amount"], 1234.56)

    def test_excel_statement_can_be_read_and_imported(self) -> None:
        buffer = io.BytesIO()
        pd.DataFrame([("Cliente A", "DUP-001", TODAY, "R$ 1.234,56")], columns=list(COLUMNS.values())).to_excel(buffer, index=False)
        buffer.name = "extrato.xlsx"

        statement = core.read_statement(buffer)
        result = core.import_statement(statement, COLUMNS, "extrato.xlsx", db_path=self.db)

        self.assertEqual(result["added"], 1)
        self.assertEqual(self.invoice_row()["amount"], 1234.56)

    def test_missing_columns_and_identical_titles_are_rejected(self) -> None:
        frame = pd.DataFrame([("Cliente A", "DUP-001", TODAY, 50)], columns=list(COLUMNS.values()))
        with self.assertRaisesRegex(ValueError, "Colunas não encontradas"):
            core.import_statement(frame, {**COLUMNS, "amount": "Inexistente"}, "bad.xlsx", db_path=self.db)

        duplicates = pd.DataFrame(
            [("Cliente A", "DUP-001", TODAY, 50), ("Cliente A", "DUP-001", TODAY, 75)],
            columns=list(COLUMNS.values()),
        )
        with self.assertRaisesRegex(ValueError, "Duplicata repetida"):
            core.import_statement(duplicates, COLUMNS, "bad.xlsx", db_path=self.db)
        self.assertTrue(core.invoices_frame(self.db).empty)

    def test_same_number_is_kept_apart_by_customer_and_due_date(self) -> None:
        rows = [
            ("Cliente A", "DUP-001", TODAY, 50),
            ("Cliente B", "DUP-001", TODAY, 75),
            ("Cliente A", "DUP-001", TODAY - timedelta(days=30), 60),
        ]
        self.import_rows(rows)
        frame = core.invoices_frame(self.db)
        self.assertEqual(sorted(frame["amount"]), [50, 60, 75])
        self.assertEqual(set(frame["source_invoice_number"]), {"DUP-001"})
        self.assertEqual(frame["invoice_number"].nunique(), 3)

    def test_next_daily_statement_marks_missing_invoice_paid_and_keeps_present_open(self) -> None:
        self.import_rows([
            ("Cliente A", "DUP-001", TODAY - timedelta(days=2), 100),
            ("Cliente A", "DUP-002", TODAY - timedelta(days=4), 200),
        ], file_hash="day-1")
        result = self.import_rows(
            [("Cliente A", "DUP-001", TODAY - timedelta(days=2), 100)],
            import_date=TODAY + timedelta(days=1),
            file_hash="day-2",
        )

        self.assertEqual(result["paid"], 1)
        self.assertEqual(self.invoice_row("DUP-001")["status"], "Aberto")
        self.assertEqual(self.invoice_row("DUP-002")["status"], "Pago")

    def test_reappearing_paid_invoice_is_reopened_and_logged(self) -> None:
        self.import_rows([("Cliente A", "DUP-001", TODAY - timedelta(days=2), 100)], file_hash="day-1")
        # A complete empty statement is invalid, so another client's record represents the next day's list.
        self.import_rows([("Cliente B", "DUP-002", TODAY - timedelta(days=3), 50)], import_date=TODAY + timedelta(days=1), file_hash="day-2")
        result = self.import_rows(
            [("Cliente A", "DUP-001", TODAY - timedelta(days=2), 100), ("Cliente B", "DUP-002", TODAY - timedelta(days=3), 50)],
            import_date=TODAY + timedelta(days=2),
            file_hash="day-3",
        )

        self.assertEqual(result["reopened"], 1)
        self.assertEqual(self.invoice_row()["status"], "Aberto")
        events = core.history_frame(self.db)["event_type"].tolist()
        self.assertIn("Duplicata reaberta", events)


class SettledAgreementTests(CobrançaTestCase):
    """A baixa no ERP só é feita após a quitação; até lá o boleto continua no relatório."""

    def setUp(self) -> None:
        super().setUp()
        self.rows = [("Cliente A", "DUP-001", TODAY - timedelta(days=40), 1000)]
        self.report = pd.DataFrame(self.rows, columns=list(COLUMNS.values()))
        self.import_rows(self.rows, file_hash="dia-1")
        self.agreement_id, _ = core.save_client_negotiation(
            "Cliente A", 0, [TODAY + timedelta(days=10)], db_path=self.db,
        )

    def set_installment(self, status: str) -> str:
        rows = core.installments_frame(self.agreement_id, self.db).to_dict("records")
        return core.update_agreement_installments(self.agreement_id, [{**row, "status": status} for row in rows], self.db)

    def preview(self) -> dict:
        return core.preview_statement(self.report, COLUMNS, db_path=self.db, file_hash="dia-2")

    def test_settled_agreement_invoice_stays_paid_and_is_listed_for_erp(self) -> None:
        self.assertEqual(self.set_installment("Paga"), "Concluído")
        preview = self.preview()
        self.assertEqual(preview["reopened"], [])
        self.assertEqual([item["Duplicata"] for item in preview["awaiting_erp"]], ["DUP-001"])
        self.assertEqual(self.import_rows(self.rows, file_hash="dia-2")["reopened"], 0)
        self.assertEqual(self.invoice_row()["status"], "Pago")
        self.assertFalse(core.contact_due("DUP-001", self.db))

    def test_agreement_in_progress_is_not_listed_for_erp(self) -> None:
        self.assertEqual(self.preview()["awaiting_erp"], [])

    def test_installment_marked_paid_by_mistake_returns_to_the_agreement(self) -> None:
        self.set_installment("Paga")
        self.assertEqual(self.set_installment("Pendente"), "Ativo")
        self.import_rows(self.rows, file_hash="dia-2")
        self.assertEqual(self.invoice_row()["status"], "Negociado")

    def test_invoice_paid_outside_an_agreement_is_still_reopened(self) -> None:
        self.import_rows([("Cliente B", "DUP-002", TODAY - timedelta(days=5), 50)], file_hash="dia-2")
        self.set_invoice_status("DUP-002", "Pago")
        self.import_rows([("Cliente B", "DUP-002", TODAY - timedelta(days=5), 50)], file_hash="dia-3")
        self.assertEqual(self.invoice_row("DUP-002")["status"], "Aberto")


class ManualInvoiceReconciliationTests(CobrançaTestCase):
    """Boletos avulsos não constam no ERP e não podem ser baixados por ausência."""

    def frame(self, rows: list[tuple]) -> pd.DataFrame:
        return pd.DataFrame(rows, columns=list(COLUMNS.values()))

    def setUp(self) -> None:
        super().setUp()
        self.manual = ("Cliente A", "AVULSO-1", TODAY - timedelta(days=5), 80)
        self.erp = ("Cliente B", "ERP-1", TODAY - timedelta(days=5), 100)
        self.gone = ("Cliente C", "ERP-2", TODAY - timedelta(days=5), 200)
        core.add_manual_invoices(self.frame([self.manual]), COLUMNS, db_path=self.db)
        self.import_rows([self.erp, self.gone], file_hash="dia-1")

    def reconcile(self, rows: list[tuple]) -> dict:
        return core.reconcile_statement(self.frame(rows), COLUMNS, "dia-2.xlsx", db_path=self.db)

    def test_daily_reconciliation_settles_only_titles_that_left_the_report(self) -> None:
        preview = core.preview_statement(self.frame([self.erp]), COLUMNS, db_path=self.db, file_hash="dia-2")
        self.assertEqual([item["Duplicata"] for item in preview["paid"]], ["ERP-2"])
        self.assertEqual(self.reconcile([self.erp])["paid"], 1)
        self.assertEqual(self.invoice_row("AVULSO-1")["status"], "Aberto")
        self.assertEqual(self.invoice_row("ERP-1")["status"], "Aberto")
        self.assertEqual(self.invoice_row("ERP-2")["status"], "Pago")

    def test_manual_invoice_follows_the_report_once_it_appears_there(self) -> None:
        self.import_rows([self.erp, self.manual], file_hash="dia-2")
        self.reconcile([self.erp])
        self.assertEqual(self.invoice_row("AVULSO-1")["status"], "Pago")

    def test_invoice_reopened_by_hand_is_not_settled_again(self) -> None:
        self.reconcile([self.erp])
        core.add_manual_invoices(self.frame([self.gone]), COLUMNS, db_path=self.db)
        self.reconcile([self.erp])
        self.assertEqual(self.invoice_row("ERP-2")["status"], "Aberto")

    def test_old_database_recovers_manual_invoices_from_history(self) -> None:
        with core.connect(self.db) as db:
            db.execute("ALTER TABLE invoices DROP COLUMN manual_entry")
        core.initialize(self.db)
        self.assertEqual(self.invoice_row("AVULSO-1")["manual_entry"], 1)
        self.assertEqual(self.invoice_row("ERP-1")["manual_entry"], 0)


class EmailsAndContactTests(CobrançaTestCase):
    def test_semicolon_email_list_accepts_multiple_recipients_and_rejects_bad_address(self) -> None:
        self.assertEqual(core.parse_customer_emails(" a@exemplo.com ;b@exemplo.org "), ["a@exemplo.com", "b@exemplo.org"])
        for invalid in ("sem-arroba", "a@b", "a @exemplo.com", "a@x.com;;ruim"):
            with self.subTest(invalid=invalid), self.assertRaises(ValueError):
                core.parse_customer_emails(invalid)

    def test_customer_email_update_is_validated_and_persisted(self) -> None:
        core.update_customer_email("Cliente A", "a@exemplo.com; b@exemplo.com", self.db)
        with core.connect(self.db) as db:
            self.assertEqual(db.execute("SELECT email FROM customers WHERE customer='Cliente A'").fetchone()[0], "a@exemplo.com; b@exemplo.com")
        with self.assertRaises(ValueError):
            core.update_customer_email("Cliente A", "inválido", self.db)

    def test_email_contains_all_recipients_template_data_and_negative_notice(self) -> None:
        self.seed_invoice(days_overdue=5)
        core.update_customer_email("Cliente A", "financeiro@exemplo.com; cobranca@exemplo.com", self.db)
        message = core.create_email("DUP-001", 1, self.db)
        body = message.get_body(preferencelist=("plain",)).get_content()

        self.assertEqual(message["To"], "financeiro@exemplo.com, cobranca@exemplo.com")
        self.assertIn("DUP-001", body)
        self.assertIn("O processo de negativação tem início 5 dias após o vencimento", body)
        self.assertIn(b"Content-Type: multipart/alternative", message.as_bytes())

    def test_email_templates_and_text_signature_are_customizable(self) -> None:
        self.seed_invoice()
        core.update_customer_email("Cliente A", "financeiro@exemplo.com", self.db)
        templates = core.get_setting("templates", self.db)
        templates["1"]["subject"] = "Personalizado {duplicata}"
        templates["1"]["body"] = "Aviso para {cliente}: {duplicata}"
        core.set_setting("templates", templates, self.db)
        core.set_setting("email_signature_text", "Equipe Financeira", self.db)
        message = core.create_email("DUP-001", 1, self.db)

        self.assertEqual(message["Subject"], "Personalizado DUP-001")
        self.assertIn("Equipe Financeira", message.get_body(preferencelist=("plain",)).get_content())

    def test_signature_image_is_embedded_in_html_email(self) -> None:
        from PIL import Image

        self.seed_invoice()
        core.update_customer_email("Cliente A", "financeiro@exemplo.com", self.db)
        image_path = self.root / "assinatura.png"
        Image.new("RGB", (2, 2), "white").save(image_path)
        core.set_setting("email_signature_image", str(image_path), self.db)
        message = core.create_email("DUP-001", 1, self.db)

        self.assertIn("html", message.get_body(preferencelist=("html",)).get_content())
        self.assertTrue(any(part.get_content_maintype() == "image" for part in message.walk()))

    def test_contact_sequence_obeys_intervals_and_maximum_of_four(self) -> None:
        self.seed_invoice(days_overdue=0)
        core.set_setting("email_intervals", [0, 2, 4, 5], self.db)
        self.assertTrue(core.contact_due("DUP-001", self.db, TODAY))
        core.record_contact("DUP-001", 1, self.db, TODAY)
        self.assertFalse(core.contact_due("DUP-001", self.db, TODAY + timedelta(days=1)))
        self.assertTrue(core.contact_due("DUP-001", self.db, TODAY + timedelta(days=2)))
        with self.assertRaisesRegex(ValueError, "ordem"):
            core.record_contact("DUP-001", 3, self.db, TODAY + timedelta(days=2))
        core.record_contact("DUP-001", 2, self.db, TODAY + timedelta(days=2))
        core.record_contact("DUP-001", 3, self.db, TODAY + timedelta(days=4))
        self.assertFalse(core.contact_due("DUP-001", self.db, TODAY + timedelta(days=4)))
        self.assertTrue(core.contact_due("DUP-001", self.db, TODAY + timedelta(days=5)))
        core.record_contact("DUP-001", 4, self.db, TODAY + timedelta(days=5))
        self.assertFalse(core.contact_due("DUP-001", self.db, TODAY + timedelta(days=10)))
        with self.assertRaisesRegex(ValueError, "ordem"):
            core.record_contact("DUP-001", 5, self.db, TODAY + timedelta(days=10))

    def test_negative_process_flag_starts_on_fifth_day_regardless_of_email_count(self) -> None:
        self.import_rows([
            ("Cliente A", "DUP-004", TODAY - timedelta(days=4), 40),
            ("Cliente A", "DUP-005", TODAY - timedelta(days=5), 50),
        ])
        frame = core.invoices_frame(self.db).set_index("invoice_number")

        self.assertEqual(frame.loc["DUP-004", "negativacao"], "")
        self.assertEqual(frame.loc["DUP-005", "negativacao"], "Início do processo")
        self.assertEqual(frame.loc["DUP-005", "email_count"], 0)

    def test_outlook_and_thunderbird_draft_launch_are_mockable_and_do_not_send(self) -> None:
        message = core.EmailMessage()
        message["To"] = "financeiro@exemplo.com"
        message["Subject"] = "Cobrança"
        message.set_content("Olá")
        with patch.object(core.sys, "platform", "win32"), patch.object(core.shutil, "which", return_value="powershell.exe"), patch.object(core.subprocess, "run", return_value=SimpleNamespace(returncode=0, stdout="", stderr="")) as run:
            core.open_outlook_draft(message)
            self.assertIn("-EncodedCommand", run.call_args.args[0])
        with patch.object(core, "_find_executable", return_value="thunderbird.exe"), patch.object(core.subprocess, "Popen") as popen:
            core.open_thunderbird_draft(message)
            self.assertEqual(popen.call_args.args[0][1], "-compose")


class NegotiationTests(CobrançaTestCase):
    def test_calculation_uses_one_percent_fine_and_simple_daily_interest(self) -> None:
        result = core.calculate_negotiation(1000, TODAY - timedelta(days=10), TODAY, 10)

        self.assertEqual(result["days_overdue"], 10)
        self.assertEqual(result["fine"], 10)
        self.assertEqual(result["interest"], 27)
        self.assertEqual(result["discountable_total"], 37)
        self.assertEqual(result["discount"], 3.70)
        self.assertEqual(result["total"], 1033.30)

    def test_no_fine_or_interest_on_due_date_and_discount_bounds(self) -> None:
        result = core.calculate_negotiation(100, TODAY, TODAY, 100)
        self.assertEqual((result["fine"], result["interest"], result["discount"], result["total"]), (0, 0, 0, 100))
        for rate in (-0.01, 100.01):
            with self.subTest(rate=rate), self.assertRaises(ValueError):
                core.calculate_negotiation(100, TODAY - timedelta(days=3), TODAY, rate)

    def test_only_customers_with_more_than_fifteen_overdue_days_are_candidates(self) -> None:
        self.import_rows([
            ("Elegível", "DUP-010", TODAY - timedelta(days=16), 100),
            ("Elegível", "DUP-011", TODAY - timedelta(days=3), 200),
            ("Não elegível", "DUP-012", TODAY - timedelta(days=15), 300),
        ])
        candidates = core.negotiation_candidates(self.db, TODAY)

        self.assertEqual(set(candidates["customer"]), {"Elegível"})
        self.assertEqual(set(candidates["invoice_number"]), {"DUP-010", "DUP-011"})

    def test_client_calculation_discounts_only_fine_and_interest(self) -> None:
        self.import_rows([
            ("Cliente A", "DUP-020", TODAY - timedelta(days=21), 1000),
            ("Cliente A", "DUP-021", TODAY - timedelta(days=5), 500),
        ])
        invoices = core.overdue_invoices_for_customer("Cliente A", self.db, TODAY)
        result = core.calculate_client_negotiation(invoices, TODAY, 10)

        self.assertEqual(result["principal"], 1500)
        self.assertEqual(result["fine"], 15)
        self.assertEqual(result["interest"], 63.45)
        self.assertEqual(result["discount"], 7.85)
        self.assertEqual(result["total"], 1570.60)

    def test_save_client_agreement_records_contact_entry_and_custom_installments(self) -> None:
        self.import_rows([
            ("Cliente A", "DUP-030", TODAY - timedelta(days=21), 1000),
            ("Cliente A", "DUP-031", TODAY - timedelta(days=5), 500),
        ])
        due_dates = [TODAY + timedelta(days=10), TODAY + timedelta(days=42)]
        agreement_id, calculation = core.save_client_negotiation(
            "Cliente A", 10, due_dates, "Condição registrada", entry_amount=300,
            entry_due_date=TODAY + timedelta(days=5), as_of=TODAY,
            contact_name="Mariana", contact_phone="11999990000", contact_email="mariana@exemplo.com",
            db_path=self.db,
        )

        self.assertEqual(calculation["installment_balance"], 1270.60)
        agreement = core.negotiations_frame(self.db).iloc[0]
        self.assertEqual(agreement["contact_name"], "Mariana")
        self.assertEqual(agreement["contact_phone"], "11999990000")
        self.assertEqual(agreement["contact_email"], "mariana@exemplo.com")
        self.assertEqual(set(core.negotiation_invoices_frame(agreement_id, self.db)["invoice_number"]), {"DUP-030", "DUP-031"})
        installments = core.installments_frame(agreement_id, self.db)
        self.assertEqual(installments["kind"].tolist(), ["Entrada", "Parcela", "Parcela"])
        self.assertEqual(installments["due_date"].tolist(), [(TODAY + timedelta(days=5)).isoformat(), due_dates[0].isoformat(), due_dates[1].isoformat()])
        self.assertAlmostEqual(installments["amount"].sum(), calculation["total"])
        self.assertEqual(self.invoice_row("DUP-030")["status"], "Negociado")

    def test_entry_can_settle_agreement_without_additional_installments(self) -> None:
        self.seed_invoice()
        result = core.calculate_client_negotiation(core.overdue_invoices_for_customer("Cliente A", self.db, TODAY), TODAY)
        agreement_id, saved = core.save_client_negotiation(
            "Cliente A", 0, [], entry_amount=result["total"], entry_due_date=TODAY + timedelta(days=1),
            as_of=TODAY, db_path=self.db,
        )

        payments = core.installments_frame(agreement_id, self.db)
        self.assertEqual(saved["installment_balance"], 0)
        self.assertEqual(len(payments), 1)
        self.assertEqual(payments.iloc[0]["kind"], "Entrada")

    def test_invalid_entry_or_missing_remaining_installments_are_rejected(self) -> None:
        self.seed_invoice()
        total = core.calculate_client_negotiation(core.overdue_invoices_for_customer("Cliente A", self.db, TODAY), TODAY)["total"]
        with self.assertRaisesRegex(ValueError, "entrada"):
            core.save_client_negotiation("Cliente A", 0, [TODAY + timedelta(days=20)], entry_amount=total + 0.01, as_of=TODAY, db_path=self.db)
        with self.assertRaisesRegex(ValueError, "pelo menos uma parcela"):
            core.save_client_negotiation("Cliente A", 0, [], entry_amount=100, entry_due_date=TODAY, as_of=TODAY, db_path=self.db)

    def test_payment_tracking_completes_agreement_and_linked_invoices(self) -> None:
        self.seed_invoice()
        agreement_id, _ = core.save_client_negotiation(
            "Cliente A", 0, [TODAY + timedelta(days=10), TODAY + timedelta(days=40)],
            as_of=TODAY, db_path=self.db,
        )
        payments = core.installments_frame(agreement_id, self.db)
        first = payments.iloc[0]
        status = core.update_agreement_installments(
            agreement_id,
            [{"id": int(first["id"]), "due_date": first["due_date"], "status": "Paga"}],
            self.db,
            when=TODAY,
        )
        self.assertEqual(status, "Ativo")
        self.assertEqual(self.invoice_row()["status"], "Negociado")
        updates = [
            {"id": int(row.id), "due_date": row.due_date, "status": "Paga"}
            for row in payments.itertuples()
        ]
        status = core.update_agreement_installments(agreement_id, updates, self.db, when=TODAY)

        self.assertEqual(status, "Concluído")
        self.assertEqual(self.invoice_row()["status"], "Pago")

    def test_payment_tracking_validates_status_ids_and_duplicate_rows(self) -> None:
        self.seed_invoice()
        agreement_id, _ = core.save_client_negotiation("Cliente A", 0, [TODAY + timedelta(days=2)], as_of=TODAY, db_path=self.db)
        item = core.installments_frame(agreement_id, self.db).iloc[0]
        update = {"id": int(item["id"]), "due_date": item["due_date"], "status": "Inválida"}
        with self.assertRaisesRegex(ValueError, "situação"):
            core.update_agreement_installments(agreement_id, [update], self.db)
        with self.assertRaisesRegex(ValueError, "mais de uma vez"):
            core.update_agreement_installments(agreement_id, [update | {"status": "Pendente"}] * 2, self.db)


class ChargeRuleTests(CobrançaTestCase):
    """Multa e juros: taxas configuráveis e vencimento no fim de semana."""

    SATURDAY = date(2026, 12, 12)

    def charges(self, due: date, as_of: date) -> tuple:
        result = core.calculate_negotiation(1000, due, as_of)
        return result["fine"], result["interest"]

    def test_weekend_due_date_can_be_paid_on_monday_without_charges(self) -> None:
        self.assertEqual(self.SATURDAY.weekday(), 5)
        sunday, monday = self.SATURDAY + timedelta(days=1), self.SATURDAY + timedelta(days=2)
        for due in (self.SATURDAY, sunday):
            with self.subTest(due=due):
                self.assertEqual(self.charges(due, sunday), (0, 0))
                self.assertEqual(self.charges(due, monday), (0, 0))

    def test_after_monday_interest_counts_from_the_original_due_date(self) -> None:
        tuesday = self.SATURDAY + timedelta(days=3)
        self.assertEqual(self.charges(self.SATURDAY, tuesday), (10, 8.10))
        self.assertEqual(self.charges(self.SATURDAY + timedelta(days=1), tuesday), (10, 5.40))

    def test_weekday_due_date_is_charged_from_the_next_day(self) -> None:
        friday = self.SATURDAY - timedelta(days=1)
        self.assertEqual(self.charges(friday, friday), (0, 0))
        self.assertEqual(self.charges(friday, self.SATURDAY), (10, 2.70))

    def test_default_rates_are_the_ones_printed_on_the_invoice(self) -> None:
        self.assertEqual(core.charge_rates(self.db), {"fine_percent": 1.0, "interest_percent": 0.27})

    def test_configured_rates_are_used_and_stored_in_the_agreement(self) -> None:
        self.seed_invoice(amount=1000, days_overdue=20)
        core.set_setting("fine_percent", 2.0, self.db)
        core.set_setting("interest_daily_percent", 0.033, self.db)
        agreement_id, result = core.save_client_negotiation("Cliente A", 0, [TODAY + timedelta(days=5)], db_path=self.db)
        self.assertEqual((result["fine"], result["interest"], result["total"]), (20, 6.60, 1026.60))
        core.set_setting("fine_percent", 1.0, self.db)
        saved = core.negotiations_frame(self.db).iloc[0]
        self.assertEqual((saved["fine_percent"], saved["interest_percent"]), (2.0, 0.033))

    def test_rates_are_validated_and_shown_in_portuguese(self) -> None:
        for rates in ({"fine_percent": -1}, {"interest_percent": 101}):
            with self.subTest(rates=rates), self.assertRaises(ValueError):
                core.calculate_negotiation(100, TODAY - timedelta(days=10), TODAY, **rates)
        self.assertEqual([core.percent_label(value) for value in (1.0, 0.27, 0.033)], ["1%", "0,27%", "0,033%"])

    def test_old_agreements_receive_the_rates_used_at_the_time(self) -> None:
        self.seed_invoice()
        core.save_client_negotiation("Cliente A", 0, [TODAY + timedelta(days=5)], db_path=self.db)
        with core.connect(self.db) as db:
            db.execute("ALTER TABLE negotiations DROP COLUMN fine_percent")
            db.execute("ALTER TABLE negotiations DROP COLUMN interest_percent")
        core.initialize(self.db)
        saved = core.negotiations_frame(self.db).iloc[0]
        self.assertEqual((saved["fine_percent"], saved["interest_percent"]), (1.0, 0.27))


class BrokenAgreementTests(CobrançaTestCase):
    """Acordo quebrado: boletos continuam baixados e o saldo fica guardado à parte."""

    def broken_setup(self) -> tuple[int, list[dict]]:
        self.seed_invoice(invoice="DUP-001", amount=1000, days_overdue=40)
        agreement_id, _ = core.save_client_negotiation(
            "Cliente A", 100,
            [TODAY - timedelta(days=10), TODAY - timedelta(days=5), TODAY + timedelta(days=20)],
            db_path=self.db,
        )
        rows = core.installments_frame(agreement_id, self.db).to_dict("records")
        rows[0]["status"] = "Paga"
        core.update_agreement_installments(agreement_id, rows, self.db)
        return agreement_id, rows

    def agreement(self, agreement_id: int) -> dict:
        frame = core.negotiations_frame(self.db)
        return frame[frame["id"] == agreement_id].iloc[0].to_dict()

    def test_break_keeps_invoices_settled_and_stores_balance_and_details(self) -> None:
        agreement_id, rows = self.broken_setup()
        balance = core.break_agreement(agreement_id, "Parou de pagar", self.db, TODAY)
        expected = round(rows[1]["amount"] + rows[2]["amount"], 2)
        self.assertEqual(balance, expected)
        saved = self.agreement(agreement_id)
        self.assertEqual(saved["agreement_status"], "Quebrado")
        self.assertEqual(saved["broken_at"], TODAY.isoformat())
        self.assertEqual(saved["broken_reason"], "Parou de pagar")
        self.assertEqual(saved["remaining_amount"], expected)
        self.assertEqual(self.invoice_row()["status"], "Negociado")
        self.assertIn("Acordo quebrado", core.history_frame(self.db)["event_type"].tolist())

    def test_broken_agreement_invoice_is_not_reopened_by_new_import(self) -> None:
        agreement_id, _ = self.broken_setup()
        core.break_agreement(agreement_id, "Parou de pagar", self.db, TODAY)
        rows = [("Cliente A", "DUP-001", TODAY - timedelta(days=40), 1000)]
        frame = pd.DataFrame(rows, columns=list(COLUMNS.values()))
        self.assertEqual(core.preview_statement(frame, COLUMNS, db_path=self.db, file_hash="novo")["reopened"], [])
        self.import_rows(rows, file_hash="novo")
        self.assertEqual(self.invoice_row()["status"], "Negociado")

    def test_break_is_validated_and_locks_installments(self) -> None:
        agreement_id, rows = self.broken_setup()
        with self.assertRaisesRegex(ValueError, "motivo"):
            core.break_agreement(agreement_id, "  ", self.db)
        with self.assertRaisesRegex(ValueError, "não encontrado"):
            core.break_agreement(999, "x", self.db)
        core.break_agreement(agreement_id, "Parou de pagar", self.db)
        with self.assertRaisesRegex(ValueError, "ativos"):
            core.break_agreement(agreement_id, "de novo", self.db)
        with self.assertRaisesRegex(ValueError, "quebrado"):
            core.update_agreement_installments(agreement_id, rows, self.db)

    def test_completed_agreement_cannot_be_broken(self) -> None:
        agreement_id, rows = self.broken_setup()
        core.update_agreement_installments(agreement_id, [{**row, "status": "Paga"} for row in rows], self.db)
        with self.assertRaisesRegex(ValueError, "ativos"):
            core.break_agreement(agreement_id, "x", self.db)

    def test_reactivation_undoes_a_mistaken_break(self) -> None:
        agreement_id, rows = self.broken_setup()
        core.break_agreement(agreement_id, "Engano", self.db)
        core.reactivate_broken_agreement(agreement_id, self.db)
        saved = self.agreement(agreement_id)
        self.assertEqual((saved["agreement_status"], saved["remaining_amount"], saved["broken_reason"]), ("Ativo", 0, ""))
        self.assertEqual(core.update_agreement_installments(agreement_id, rows, self.db), "Ativo")
        with self.assertRaisesRegex(ValueError, "quebrados"):
            core.reactivate_broken_agreement(agreement_id, self.db)

    def test_balance_moves_from_installments_to_its_own_indicator(self) -> None:
        agreement_id, rows = self.broken_setup()
        before = core.financial_indicators(self.db, TODAY)
        self.assertEqual(before["agreement_overdue"], rows[1]["amount"])
        self.assertEqual(before["broken_balance"], 0)
        balance = core.break_agreement(agreement_id, "Parou de pagar", self.db, TODAY)
        after = core.financial_indicators(self.db, TODAY)
        self.assertEqual((after["agreement_overdue"], after["agreement_pending"]), (0, 0))
        self.assertEqual(after["broken_balance"], balance)
        self.assertEqual(after["agreement_paid"], before["agreement_paid"])
        self.assertEqual(core.financial_indicators(self.db, TODAY, "Anual", TODAY.year - 1)["broken_balance"], 0)
        summary = core.agreement_status_summary(self.db, TODAY).set_index("Situação")
        self.assertEqual(summary.loc["Quebrado", "Saldo remanescente (R$)"], balance)
        self.assertEqual(summary.loc["Quebrado", "Parcelas vencidas (R$)"], 0)

    def test_report_lists_pending_installments_and_balance(self) -> None:
        agreement_id, rows = self.broken_setup()
        balance = core.break_agreement(agreement_id, "Parou de pagar", self.db, TODAY)
        report = core.build_report_data("Saldos de acordos quebrados", customer="Cliente A", db_path=self.db, as_of=TODAY)
        line = report.iloc[0]
        self.assertEqual(line["Saldo remanescente"], balance)
        self.assertEqual(line["Valor pago"], rows[0]["amount"])
        self.assertEqual(line["Duplicatas"], "DUP-001")
        self.assertEqual(line["Motivo"], "Parou de pagar")
        self.assertIn((TODAY + timedelta(days=20)).strftime("%d/%m/%Y"), line["Parcelas pendentes"])
        self.assertNotIn((TODAY - timedelta(days=10)).strftime("%d/%m/%Y"), line["Parcelas pendentes"])
        self.assertTrue(core.report_pdf_bytes("Saldos de acordos quebrados", report, "Teste", self.db).startswith(b"%PDF"))
        self.assertTrue(core.build_report_data("Saldos de acordos quebrados", customer="Cliente B", db_path=self.db).empty)

    def test_database_created_before_this_change_is_upgraded(self) -> None:
        agreement_id, _ = self.broken_setup()
        with core.connect(self.db) as db:
            for column in ("broken_at", "broken_reason", "remaining_amount"):
                db.execute(f"ALTER TABLE negotiations DROP COLUMN {column}")
        core.initialize(self.db)
        self.assertEqual(self.agreement(agreement_id)["remaining_amount"], 0)
        self.assertGreater(core.break_agreement(agreement_id, "Parou de pagar", self.db), 0)


class IndicatorsBackupAndSettingsTests(CobrançaTestCase):
    def test_indicators_separate_open_paid_and_agreement_amounts(self) -> None:
        self.import_rows([
            ("Aberto", "DUP-040", TODAY - timedelta(days=2), 100),
            ("Pago", "DUP-041", TODAY - timedelta(days=3), 200),
            ("Acordo", "DUP-042", TODAY - timedelta(days=20), 500),
        ])
        self.set_invoice_status("DUP-041", "Pago")
        agreement_id, result = core.save_client_negotiation(
            "Acordo", 0, [TODAY - timedelta(days=1), TODAY + timedelta(days=1), TODAY + timedelta(days=10)],
            as_of=TODAY, db_path=self.db,
        )
        payments = core.installments_frame(agreement_id, self.db)
        core.update_agreement_installments(
            agreement_id,
            [{"id": int(payments.iloc[1]["id"]), "due_date": payments.iloc[1]["due_date"], "status": "Paga"}],
            self.db,
            when=TODAY,
        )
        indicators = core.financial_indicators(self.db, TODAY)

        self.assertEqual(indicators["overdue_open"], 100)
        self.assertEqual(indicators["overdue_paid"], 200)
        self.assertEqual(indicators["agreement_total"], result["total"])
        self.assertGreater(indicators["agreement_paid"], 0)
        self.assertGreater(indicators["agreement_overdue"], 0)
        self.assertGreater(indicators["agreement_pending"], 0)

    def test_aging_summary_has_the_same_shape_without_data(self) -> None:
        empty = core.aging_summary(self.db)
        self.seed_invoice()
        filled = core.aging_summary(self.db)
        self.assertEqual(empty.index.name, filled.index.name)
        self.assertEqual(list(empty.index), list(filled.index))
        self.assertEqual(list(empty.columns), list(filled.columns))

    def test_values_are_written_in_brazilian_format(self) -> None:
        self.assertEqual(core.currency_label(1892.95), "R$ 1.892,95")
        self.assertEqual(core.currency_label(0), "R$ 0,00")

    def test_aging_summary_uses_five_expected_buckets(self) -> None:
        rows = [(f"Cliente {days}", f"DUP-{days}", TODAY - timedelta(days=days), 10) for days in (1, 6, 16, 31, 61)]
        self.import_rows(rows)
        summary = core.aging_summary(self.db, TODAY)

        self.assertEqual(list(summary.index), ["1–5 dias", "6–15 dias", "16–30 dias", "31–60 dias", "Mais de 60 dias"])
        self.assertEqual(summary["Boletos"].sum(), 5)

    def test_excel_backup_has_operational_sheets_and_contact_fields(self) -> None:
        self.seed_invoice()
        core.save_client_negotiation(
            "Cliente A", 0, [TODAY + timedelta(days=10)], as_of=TODAY,
            contact_name="Mariana", contact_phone="11999", contact_email="m@exemplo.com", db_path=self.db,
        )
        backup = core.export_backup(self.root / "backups", self.db, "backup_teste.xlsx")

        workbook = load_workbook(backup, read_only=True, data_only=True)
        self.assertIn("Negociacoes", workbook.sheetnames)
        self.assertIn("Parcelas", workbook.sheetnames)
        headers = next(workbook["Negociacoes"].iter_rows(values_only=True))
        values = next(workbook["Negociacoes"].iter_rows(min_row=2, values_only=True))
        self.assertIn("contact_name", headers)
        self.assertEqual(values[headers.index("contact_name")], "Mariana")
        workbook.close()

    def test_reset_clears_operational_records_but_preserves_settings_and_templates(self) -> None:
        self.seed_invoice()
        core.update_customer_email("Cliente A", "c@exemplo.com", self.db)
        core.set_setting("company_name", "Empresa de teste", self.db)
        before = core.get_setting("templates", self.db)

        removed = core.reset_operational_data(self.db)

        self.assertEqual(removed["invoices"], 1)
        self.assertTrue(core.invoices_frame(self.db).empty)
        self.assertEqual(core.get_setting("company_name", self.db), "Empresa de teste")
        self.assertEqual(core.get_setting("templates", self.db), before)

    def test_configuration_settings_round_trip(self) -> None:
        values = {
            "company_name": "Nome exibido",
            "company_legal_name": "Razão Social Ltda.",
            "company_cnpj": "12.345.678/0001-90",
            "company_phone": "(11) 3000-0000",
            "company_email": "financeiro@empresa.com",
            "brand_color": "#123456",
            "ui_theme": "Alto contraste",
            "ui_font_size": "Grande",
            "email_intervals": [0, 3, 7],
        }
        for key, value in values.items():
            core.set_setting(key, value, self.db)
        self.assertEqual({key: core.get_setting(key, self.db) for key in values}, values)

    def test_pdf_term_is_generated_and_contains_pdf_signature(self) -> None:
        self.seed_invoice()
        agreement_id, _ = core.save_client_negotiation(
            "Cliente A", 0, [TODAY + timedelta(days=10)], as_of=TODAY,
            contact_name="Mariana", contact_phone="11999", contact_email="m@exemplo.com", db_path=self.db,
        )
        core.set_setting("backup_dir", str(self.root / "backups"), self.db)

        pdf_path = core.generate_agreement_pdf(agreement_id, self.db)

        self.assertTrue(pdf_path.is_file())
        self.assertEqual(pdf_path.read_bytes()[:5], b"%PDF-")
        self.assertEqual(pdf_path.parent.name, "acordos")
        self.assertTrue(core.agreement_pdf_path(agreement_id, self.db).is_file())

    def test_monthly_and_annual_indicators_filter_by_relevant_event_dates(self) -> None:
        # Data fixa: com a data de hoje, o teste falharia no começo e no fim do mês.
        reference = date(2026, 6, 15)
        previous_month_end = date(reference.year, reference.month, 1) - timedelta(days=1)
        previous_month_date = previous_month_end.replace(day=min(10, previous_month_end.day))
        self.import_rows([
            ("Cliente atual", "DUP-MES", reference - timedelta(days=2), 100),
            ("Cliente anterior", "DUP-MES-ANT", previous_month_date, 200),
        ], file_hash="before-reconcile")
        self.import_rows(
            [("Cliente atual", "DUP-MES", reference - timedelta(days=2), 100)],
            import_date=reference + timedelta(days=1),
            file_hash="after-reconcile",
        )

        monthly = core.financial_indicators(self.db, reference, "Mensal", reference.year, reference.month)
        annual = core.financial_indicators(self.db, reference, "Anual", reference.year)
        previous_month = core.financial_indicators(self.db, reference, "Mensal", previous_month_date.year, previous_month_date.month)

        self.assertEqual(monthly["overdue_open"], 100)
        self.assertEqual(monthly["overdue_paid"], 200)
        self.assertEqual(annual["overdue_open"], 100)
        self.assertEqual(annual["overdue_paid"], 200)
        self.assertEqual(previous_month["overdue_open"], 0)
        self.assertEqual(previous_month["overdue_paid"], 0)

    def test_operational_reports_apply_period_and_customer_filters(self) -> None:
        due = TODAY - timedelta(days=20)
        paid_on = TODAY + timedelta(days=1)
        installment_due = TODAY + timedelta(days=3)
        previous_month_end = date(TODAY.year, TODAY.month, 1) - timedelta(days=1)
        previous_month_date = previous_month_end.replace(day=min(10, previous_month_end.day))
        self.import_rows([
            ("Cliente A", "DUP-REP-1", due, 1000),
            ("Cliente B", "DUP-REP-2", previous_month_date, 200),
        ], file_hash="reports-before")
        self.import_rows(
            [("Cliente A", "DUP-REP-1", due, 1000)],
            import_date=paid_on,
            file_hash="reports-after",
        )
        core.update_customer_email("Cliente A", "financeiro@exemplo.com", self.db)
        core.record_contact("DUP-REP-1", 1, self.db, TODAY)
        opened = core.build_report_data("Boletos em aberto", "Mensal", due.year, due.month, "Cliente A", self.db, TODAY)
        other_year = core.build_report_data("Boletos em aberto", "Mensal", due.year - 1, due.month, "Cliente A", self.db, TODAY)
        aging = core.build_report_data("Atrasos por cliente", "Mensal", due.year, due.month, "Cliente A", self.db, TODAY)
        agreement_id, _ = core.save_client_negotiation(
            "Cliente A", 0, [installment_due], as_of=TODAY,
            contact_name="Mariana", contact_phone="11999", contact_email="m@exemplo.com", db_path=self.db,
        )

        paid = core.build_report_data("Boletos pagos", "Mensal", paid_on.year, paid_on.month, "Cliente B", self.db, paid_on)
        deals = core.build_report_data("Negociações", "Anual", TODAY.year, customer="Cliente A", db_path=self.db, as_of=TODAY)
        installments = core.build_report_data("Parcelas de acordos", "Mensal", installment_due.year, installment_due.month, "Cliente A", self.db, TODAY)
        contacts = core.build_report_data("Histórico de contatos", "Mensal", TODAY.year, TODAY.month, "Cliente A", self.db, TODAY)

        self.assertEqual(opened["Duplicata"].tolist(), ["DUP-REP-1"])
        self.assertTrue(other_year.empty)
        self.assertEqual(paid["Duplicata"].tolist(), ["DUP-REP-2"])
        self.assertEqual(deals.iloc[0]["Boletos"], 1)
        self.assertEqual(installments["Tipo"].tolist(), ["Parcela"])
        self.assertIn("E-mail 1 registrado", contacts["Contato"].tolist())
        self.assertEqual(aging.iloc[0]["Valor vencido (R$)"], 1000)
        self.assertEqual(core.report_customer_options(self.db), ["Cliente A", "Cliente B"])
        self.assertGreater(agreement_id, 0)

    def test_report_pdf_is_generated_even_for_empty_selection(self) -> None:
        frame = core.build_report_data("Boletos em aberto", db_path=self.db)
        pdf = core.report_pdf_bytes("Boletos em aberto", frame, "Todos os períodos", self.db)
        empty_recovery = core.recovery_by_period("Mensal", TODAY.year, TODAY.month, self.db, TODAY)

        self.assertTrue(pdf.startswith(b"%PDF-"))
        self.assertEqual(len(empty_recovery), (date(TODAY.year + (TODAY.month == 12), 1 if TODAY.month == 12 else TODAY.month + 1, 1) - date(TODAY.year, TODAY.month, 1)).days)
        self.assertEqual(float(empty_recovery.sum().sum()), 0.0)


if __name__ == "__main__":
    unittest.main(verbosity=2)
