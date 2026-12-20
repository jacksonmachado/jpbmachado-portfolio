"""Confere se os relatórios fictícios passam pelo sistema como um relatório do ERP."""

from __future__ import annotations

import importlib.util
import io
import sys
import tempfile
import unittest
from datetime import date, timedelta
from pathlib import Path

import Cobranca as core

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "demonstracao"))
import gerar_relatorios as demo  # noqa: E402

COLUMNS = {
    "customer": "Cliente",
    "customer_code": "Código da empresa",
    "emp_code": "EMP",
    "invoice": "Duplicata",
    "due": "Vencimento",
    "amount": "Valor da duplicata",
}


@unittest.skipUnless(importlib.util.find_spec("xlwt"), "xlwt não instalado (demonstracao/requirements.txt)")
class DemonstrationTests(unittest.TestCase):
    def setUp(self) -> None:
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        self.root = Path(self.temp.name)
        self.db = self.root / "cobranca.sqlite3"
        core.initialize(self.db)

    def load(self, day: int):
        """Mesmo caminho da tela: .xls do ERP -> planilha estruturada -> leitura."""
        path = demo.gerar_relatorio(day, self.root / f"dia_{day}.xls")
        prepared = core.read_erp_report(io.BytesIO(path.read_bytes()))
        upload = io.BytesIO(core.erp_report_xlsx_bytes(prepared))
        upload.name = f"dia_{day}.xlsx"
        return core.read_prepared_erp(upload)

    def test_every_title_is_read_with_its_data(self) -> None:
        for day in (1, 2):
            with self.subTest(day=day):
                frame = self.load(day)
                expected = sorted(
                    (demo.CLIENTES[t[0]], f"{t[0]:08d}", f"{t[1]:03d}", t[2], date.today() - timedelta(days=t[3]), t[5])
                    for t in demo.titulos_do_dia(day)
                )
                read = sorted(
                    (r["Cliente"], str(r["Código da empresa"]).zfill(8), str(r["EMP"]).zfill(3), r["Duplicata"], r["Vencimento"].date(), r["Valor da duplicata"])
                    for r in frame.to_dict("records")
                )
                self.assertEqual(read, expected)

    def test_reports_only_bring_overdue_titles_on_their_own_day(self) -> None:
        self.assertTrue(all(t[3] >= 2 for t in demo.titulos_do_dia(1)))
        self.assertTrue(all(t[3] >= 1 for t in demo.titulos_do_dia(2)))
        self.assertTrue(all("Exemplo" in name for name in demo.CLIENTES.values()))

    def test_second_day_settles_what_left_the_report(self) -> None:
        for day in (1, 2):
            importable, cash = core.split_cash_titles(self.load(day))
            self.assertEqual(len(cash), sum(t[4] == 0 for t in demo.titulos_do_dia(day)))
            core.import_statement(importable, COLUMNS, f"dia_{day}", db_path=self.db, file_hash=str(day), reconcile_missing=False)
            core.reconcile_statement(importable, COLUMNS, f"dia_{day}", db_path=self.db)
        frame = core.invoices_frame(self.db)
        paid = frame[frame["status"] == "Pago"]["source_invoice_number"].tolist()
        self.assertEqual(sorted(paid), sorted(t[2] for t in demo.TITULOS if t[6] == demo.SO_DIA_1))
        self.assertEqual(len(frame[frame["status"] == "Aberto"]), sum(t[4] > 0 for t in demo.titulos_do_dia(2)))


if __name__ == "__main__":
    unittest.main(verbosity=2)
