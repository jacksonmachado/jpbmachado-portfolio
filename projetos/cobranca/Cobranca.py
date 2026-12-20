"""Core business logic for the local accounts-receivable application."""

from __future__ import annotations

import base64
import hashlib
import html
import json
import mimetypes
import shutil
import sqlite3
import subprocess
import sys
import tempfile
import re
import unicodedata
from decimal import Decimal, ROUND_HALF_UP
from html import escape as html_escape
from contextlib import contextmanager
from datetime import date, datetime, timedelta
from email.message import EmailMessage
from pathlib import Path
from typing import Any

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


BASE_DIR = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else Path(__file__).resolve().parent
DATA_DIR = BASE_DIR / "dados"
DB_PATH = DATA_DIR / "cobranca.sqlite3"
BACKUP_DIR = BASE_DIR / "backups"
# Padrões; os valores em uso ficam na tela de Configurações.
DEFAULT_FINE_PERCENT = 1.0
DEFAULT_INTEREST_DAILY_PERCENT = 0.27


def _money_round(value: float) -> float:
    """Round currency to cents using the conventional half-up rule."""
    return float(Decimal(str(value)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def percent_label(value: float) -> str:
    """Escreve a taxa em português: 0.27 vira '0,27%'."""
    return f"{float(value):g}%".replace(".", ",")


def currency_label(value: float) -> str:
    return f"R$ {value:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

DEFAULT_TEMPLATES = {
    "1": {
        "name": "1º aviso de cobrança",
        "subject": "Lembrete de boleto vencido — {empresa}",
        "body": "Olá, {cliente},\n\nIdentificamos que a duplicata {duplicata}, no valor de {valor}, venceu em {vencimento} e permanece em aberto.\n\nPedimos, por gentileza, que verifique o pagamento. O processo de negativação tem início 5 dias após o vencimento.\n\nSe o pagamento já foi realizado, desconsidere esta mensagem e nos envie o comprovante para conferência.\n\nAtenciosamente,\n{empresa}",
    },
    "2": {
        "name": "2º lembrete de cobrança",
        "subject": "2º lembrete: boleto em aberto — {empresa}",
        "body": "Olá, {cliente},\n\nEste é nosso segundo lembrete sobre a duplicata {duplicata}, no valor de {valor}, vencida em {vencimento}. Até o momento, ela consta em aberto em nosso sistema.\n\nPedimos que regularize a pendência ou entre em contato para conversarmos. O processo de negativação tem início 5 dias após o vencimento.\n\nCaso já tenha pago, por favor, envie o comprovante para conferência.\n\nAtenciosamente,\n{empresa}",
    },
    "3": {
        "name": "3º aviso de cobrança",
        "subject": "Aviso final: boleto em aberto — {empresa}",
        "body": "Olá, {cliente},\n\nAinda consta em aberto a duplicata {duplicata}, no valor de {valor}, vencida em {vencimento}. Este é nosso terceiro aviso por e-mail.\n\nEntre em contato para regularizar ou negociar a pendência. O processo de negativação tem início 5 dias após o vencimento, conforme informado anteriormente.\n\nSe já efetuou o pagamento, envie o comprovante para que possamos atualizar o cadastro.\n\nAtenciosamente,\n{empresa}",
    },
    "4": {
        "name": "4º aviso — título negativado",
        "subject": "Aviso: título negativado — {empresa}",
        "body": "Olá, {cliente},\n\nInformamos que a duplicata {duplicata}, no valor de {valor}, vencida em {vencimento}, consta como negativada.\n\nEntre em contato para regularizar a pendência ou conversar sobre uma negociação. Se o pagamento já foi realizado, envie o comprovante para conferência e atualização das informações.\n\nAtenciosamente,\n{empresa}",
    },
    "5": {
        "name": "Primeiro contato — atraso antigo sem e-mail anterior",
        "subject": "Contato sobre boleto vencido — {empresa}",
        "body": "Olá, {cliente},\n\nEste é nosso primeiro contato por e-mail sobre a duplicata {duplicata}, no valor de {valor}, vencida em {vencimento}. Identificamos que ela permanece em aberto há vários dias.\n\nPedimos que verifique a pendência e entre em contato para regularizar ou negociar. A partir do quinto dia de atraso, pode ser iniciado o processo de negativação, conforme nossa política de cobrança. Se o pagamento já foi feito, envie o comprovante para conferência.\n\nAtenciosamente,\n{empresa}",
    },
    "consolidado": {
        "name": "Cobrança consolidada por cliente",
        "subject": "Posição de títulos em aberto — {empresa}",
        "body": "Olá, {cliente},\n\nSegue a posição de {quantidade} parcela(s) que constam em aberto em nosso sistema:\n\n{parcelas}\n\nValor total em aberto: {valor_total}\n\nPedimos, por gentileza, que verifique os pagamentos. Se alguma parcela já foi paga, envie o comprovante para conferência e atualização do cadastro.\n\nAtenciosamente,\n{empresa}",
    },
    "proposta": {
        "name": "Envio de proposta de pagamento",
        "subject": "Proposta de pagamento — {empresa}",
        "body": "Olá, {cliente},\n\nConforme nossa conversa, segue anexa a proposta de pagamento dos títulos em aberto.\n\nValor proposto: {valor}\nEntrada: {entrada}\nCondições das parcelas: {parcelas}\nTítulos incluídos: {duplicatas}\n\nPor favor, responda a este e-mail confirmando se aceita as condições. O acordo será formalizado após a confirmação e o registro pela nossa equipe.\n\nAtenciosamente,\n{empresa}",
    },
    "termo": {
        "name": "Envio de termo de acordo",
        "subject": "Termo de acordo para assinatura — {empresa}",
        "body": "Olá, {cliente},\n\nSegue anexo o termo do acordo de pagamento formalizado com nossa equipe.\n\nValor do acordo: {valor}\nEntrada: {entrada}\nCondições das parcelas: {parcelas}\nTítulos incluídos: {duplicatas}\n\nPor favor, confira os dados, assine o documento e devolva uma cópia para nosso controle. Guarde também uma via do termo.\n\nAtenciosamente,\n{empresa}",
    },
}

DEFAULT_SETTINGS = {
    "company_name": "Sua empresa",
    "email_intervals": [0, 2, 4, 5],
    "negotiation_threshold_days": 15,
    "fine_percent": DEFAULT_FINE_PERCENT,
    "interest_daily_percent": DEFAULT_INTEREST_DAILY_PERCENT,
    "followup_steps": [
        {"days": 7, "action": "Contato telefônico"},
        {"days": 15, "action": "Encaminhar para negociação"},
    ],
    "backup_dir": str(BACKUP_DIR),
    "logo_path": "",
    "brand_color": "#2563EB",
    "company_cnpj": "",
    "company_legal_name": "",
    "company_phone": "",
    "company_address": "",
    "company_email": "",
    "email_signature_text": "",
    "email_signature_image": "",
    "ui_theme": "Claro",
    "ui_font_size": "Padrão",
    "templates": DEFAULT_TEMPLATES,
}


@contextmanager
def connect(db_path: Path | str = DB_PATH):
    path = Path(db_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    conn = sqlite3.connect(path)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    try:
        with conn:
            yield conn
    finally:
        conn.close()


def initialize(db_path: Path | str = DB_PATH) -> None:
    with connect(db_path) as db:
        db.executescript(
            """
            CREATE TABLE IF NOT EXISTS invoices (
                invoice_number TEXT PRIMARY KEY,
                customer TEXT NOT NULL,
                customer_code TEXT NOT NULL DEFAULT '',
                emp_code TEXT NOT NULL DEFAULT '',
                amount REAL NOT NULL,
                due_date TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'Aberto',
                manual_paid INTEGER NOT NULL DEFAULT 0,
                manual_entry INTEGER NOT NULL DEFAULT 0,
                first_seen TEXT NOT NULL,
                last_seen TEXT NOT NULL,
                email_count INTEGER NOT NULL DEFAULT 0,
                last_contact TEXT,
                collection_deferred_until TEXT,
                followup_action TEXT,
                negative_since TEXT,
                updated_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS invoice_identity_map (
                customer TEXT NOT NULL,
                customer_code TEXT NOT NULL DEFAULT '',
                source_invoice_number TEXT NOT NULL,
                due_date TEXT NOT NULL,
                emp_code TEXT NOT NULL DEFAULT '',
                invoice_key TEXT NOT NULL UNIQUE,
                PRIMARY KEY(customer, customer_code, source_invoice_number, due_date, emp_code)
            );
            CREATE TABLE IF NOT EXISTS customers (
                customer TEXT PRIMARY KEY,
                email TEXT NOT NULL DEFAULT '',
                updated_at TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS import_batches (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                import_date TEXT NOT NULL,
                file_hash TEXT NOT NULL,
                filename TEXT NOT NULL,
                rows_seen INTEGER NOT NULL,
                created_at TEXT NOT NULL,
                UNIQUE(import_date, file_hash)
            );
            CREATE TABLE IF NOT EXISTS cash_payment_exclusions (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                customer TEXT NOT NULL,
                customer_code TEXT NOT NULL DEFAULT '',
                emp_code TEXT NOT NULL DEFAULT '',
                source_invoice_number TEXT NOT NULL,
                registration_date TEXT NOT NULL,
                due_date TEXT NOT NULL,
                amount REAL NOT NULL,
                first_detected TEXT NOT NULL,
                last_detected TEXT NOT NULL,
                UNIQUE(customer, customer_code, emp_code, source_invoice_number, due_date)
            );
            CREATE TABLE IF NOT EXISTS history (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                event_date TEXT NOT NULL,
                invoice_number TEXT,
                event_type TEXT NOT NULL,
                details TEXT NOT NULL
            );
            CREATE TABLE IF NOT EXISTS negotiations (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                invoice_number TEXT NOT NULL,
                client TEXT NOT NULL DEFAULT '',
                created_at TEXT NOT NULL,
                principal REAL NOT NULL,
                days_overdue INTEGER NOT NULL,
                fine REAL NOT NULL,
                interest REAL NOT NULL,
                discount REAL NOT NULL,
                total REAL NOT NULL,
                installments INTEGER NOT NULL,
                entry_amount REAL NOT NULL DEFAULT 0,
                entry_due_date TEXT,
                pdf_path TEXT,
                contact_name TEXT NOT NULL DEFAULT '',
                contact_phone TEXT NOT NULL DEFAULT '',
                contact_email TEXT NOT NULL DEFAULT '',
                notes TEXT NOT NULL DEFAULT '',
                agreement_status TEXT NOT NULL DEFAULT 'Ativo',
                broken_at TEXT,
                broken_reason TEXT NOT NULL DEFAULT '',
                remaining_amount REAL NOT NULL DEFAULT 0,
                fine_percent REAL NOT NULL DEFAULT 1.0,
                interest_percent REAL NOT NULL DEFAULT 0.27,
                FOREIGN KEY(invoice_number) REFERENCES invoices(invoice_number)
            );
            CREATE TABLE IF NOT EXISTS negotiation_invoices (
                negotiation_id INTEGER NOT NULL,
                invoice_number TEXT NOT NULL,
                principal REAL NOT NULL,
                days_overdue INTEGER NOT NULL,
                fine REAL NOT NULL,
                interest REAL NOT NULL,
                PRIMARY KEY(negotiation_id, invoice_number),
                FOREIGN KEY(negotiation_id) REFERENCES negotiations(id),
                FOREIGN KEY(invoice_number) REFERENCES invoices(invoice_number)
            );
            CREATE TABLE IF NOT EXISTS installments (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                negotiation_id INTEGER NOT NULL,
                installment_number INTEGER NOT NULL,
                amount REAL NOT NULL,
                due_date TEXT NOT NULL,
                status TEXT NOT NULL DEFAULT 'Pendente',
                paid_at TEXT,
                kind TEXT NOT NULL DEFAULT 'Parcela',
                FOREIGN KEY(negotiation_id) REFERENCES negotiations(id)
            );
            CREATE TABLE IF NOT EXISTS settings (
                key TEXT PRIMARY KEY,
                value TEXT NOT NULL
            );
            """
        )
        invoice_columns = {row["name"] for row in db.execute("PRAGMA table_info(invoices)")}
        if "manual_paid" not in invoice_columns:
            db.execute("ALTER TABLE invoices ADD COLUMN manual_paid INTEGER NOT NULL DEFAULT 0")
        if "manual_entry" not in invoice_columns:
            db.execute("ALTER TABLE invoices ADD COLUMN manual_entry INTEGER NOT NULL DEFAULT 0")
            # Bancos antigos: recupera pelo histórico os avulsos que nunca vieram em um relatório.
            db.execute(
                "UPDATE invoices SET manual_entry=1 WHERE status='Aberto' AND EXISTS (SELECT 1 FROM history h "
                "WHERE h.invoice_number=invoices.invoice_number AND h.event_date=invoices.last_seen "
                "AND h.event_type IN ('Duplicata cadastrada manualmente', 'Duplicata reaberta manualmente'))"
            )
        for column in ("customer_code", "emp_code"):
            if column not in invoice_columns:
                db.execute(f"ALTER TABLE invoices ADD COLUMN {column} TEXT NOT NULL DEFAULT ''")
        if "collection_deferred_until" not in invoice_columns:
            db.execute("ALTER TABLE invoices ADD COLUMN collection_deferred_until TEXT")
        identity_columns = {row["name"] for row in db.execute("PRAGMA table_info(invoice_identity_map)")}
        if not {"customer_code", "emp_code"}.issubset(identity_columns):
            db.execute("ALTER TABLE invoice_identity_map RENAME TO invoice_identity_map_legacy")
            db.execute(
                "CREATE TABLE invoice_identity_map (customer TEXT NOT NULL, customer_code TEXT NOT NULL DEFAULT '', "
                "source_invoice_number TEXT NOT NULL, due_date TEXT NOT NULL, emp_code TEXT NOT NULL DEFAULT '', "
                "invoice_key TEXT NOT NULL UNIQUE, PRIMARY KEY(customer, customer_code, source_invoice_number, due_date, emp_code))"
            )
            db.execute(
                "INSERT OR IGNORE INTO invoice_identity_map(customer, source_invoice_number, due_date, invoice_key) "
                "SELECT customer, source_invoice_number, due_date, invoice_key FROM invoice_identity_map_legacy"
            )
            db.execute("DROP TABLE invoice_identity_map_legacy")
        negotiation_columns = {row["name"] for row in db.execute("PRAGMA table_info(negotiations)")}
        if "client" not in negotiation_columns:
            db.execute("ALTER TABLE negotiations ADD COLUMN client TEXT NOT NULL DEFAULT ''")
        if "agreement_status" not in negotiation_columns:
            db.execute("ALTER TABLE negotiations ADD COLUMN agreement_status TEXT NOT NULL DEFAULT 'Ativo'")
        if "entry_amount" not in negotiation_columns:
            db.execute("ALTER TABLE negotiations ADD COLUMN entry_amount REAL NOT NULL DEFAULT 0")
        if "entry_due_date" not in negotiation_columns:
            db.execute("ALTER TABLE negotiations ADD COLUMN entry_due_date TEXT")
        if "pdf_path" not in negotiation_columns:
            db.execute("ALTER TABLE negotiations ADD COLUMN pdf_path TEXT")
        # Acordos antigos foram calculados com as taxas que eram fixas no código.
        for column, rate in (("fine_percent", 1.0), ("interest_percent", 0.27)):
            if column not in negotiation_columns:
                db.execute(f"ALTER TABLE negotiations ADD COLUMN {column} REAL NOT NULL DEFAULT {rate}")
        if "broken_at" not in negotiation_columns:
            db.execute("ALTER TABLE negotiations ADD COLUMN broken_at TEXT")
        if "remaining_amount" not in negotiation_columns:
            db.execute("ALTER TABLE negotiations ADD COLUMN remaining_amount REAL NOT NULL DEFAULT 0")
        for column in ("contact_name", "contact_phone", "contact_email", "broken_reason"):
            if column not in negotiation_columns:
                db.execute(f"ALTER TABLE negotiations ADD COLUMN {column} TEXT NOT NULL DEFAULT ''")
        installment_columns = {row["name"] for row in db.execute("PRAGMA table_info(installments)")}
        if "paid_at" not in installment_columns:
            db.execute("ALTER TABLE installments ADD COLUMN paid_at TEXT")
        if "kind" not in installment_columns:
            db.execute("ALTER TABLE installments ADD COLUMN kind TEXT NOT NULL DEFAULT 'Parcela'")
        db.execute(
            "UPDATE negotiations SET client = COALESCE((SELECT customer FROM invoices WHERE invoice_number=negotiations.invoice_number), '') WHERE client = ''"
        )
        db.execute(
            "INSERT OR IGNORE INTO negotiation_invoices(negotiation_id, invoice_number, principal, days_overdue, fine, interest) "
            "SELECT n.id, n.invoice_number, n.principal, n.days_overdue, n.fine, n.interest FROM negotiations n"
        )
        db.execute(
            "UPDATE invoices SET status='Negociado' WHERE invoice_number IN ("
            "SELECT ni.invoice_number FROM negotiation_invoices ni JOIN negotiations n ON n.id=ni.negotiation_id "
            "WHERE n.agreement_status IN ('Ativo', 'Quebrado')) AND status='Aberto'"
        )
        for key, value in DEFAULT_SETTINGS.items():
            db.execute(
                "INSERT OR IGNORE INTO settings(key, value) VALUES (?, ?)",
                (key, json.dumps(value, ensure_ascii=False)),
            )


def get_setting(key: str, db_path: Path | str = DB_PATH) -> Any:
    with connect(db_path) as db:
        row = db.execute("SELECT value FROM settings WHERE key = ?", (key,)).fetchone()
    value = json.loads(row["value"]) if row else DEFAULT_SETTINGS[key]
    if key == "templates":
        templates = {**DEFAULT_TEMPLATES, **value}
        consolidated = templates.get("consolidado", {})
        body = consolidated.get("body")
        if isinstance(body, str):
            def use_parcela(match: re.Match[str]) -> str:
                word = match.group(0)
                replacement = "parcela" if word.islower() else "Parcela"
                if word.lower().endswith("s"):
                    replacement += "s"
                if word.lower().endswith("(s)"):
                    replacement += "(s)"
                return replacement

            consolidated["body"] = re.sub(r"duplicata(?:\(s\)|s)?", use_parcela, body, flags=re.IGNORECASE)
        return templates
    return value


def charge_rates(db_path: Path | str = DB_PATH) -> dict[str, float]:
    """Taxas configuradas, no formato aceito pelas funções de cálculo."""
    return {
        "fine_percent": float(get_setting("fine_percent", db_path)),
        "interest_percent": float(get_setting("interest_daily_percent", db_path)),
    }


def set_setting(key: str, value: Any, db_path: Path | str = DB_PATH) -> None:
    with connect(db_path) as db:
        db.execute(
            "INSERT INTO settings(key, value) VALUES (?, ?) "
            "ON CONFLICT(key) DO UPDATE SET value = excluded.value",
            (key, json.dumps(value, ensure_ascii=False)),
        )


def _log(db: sqlite3.Connection, invoice: str | None, event: str, details: str, when: date) -> None:
    db.execute(
        "INSERT INTO history(event_date, invoice_number, event_type, details) VALUES (?, ?, ?, ?)",
        (when.isoformat(), invoice, event, details),
    )


def _parse_amount(value: Any) -> float:
    if pd.isna(value):
        raise ValueError("valor vazio")
    if isinstance(value, (int, float)):
        return round(float(value), 2)
    text = str(value).strip().replace("R$", "").replace(" ", "")
    if "," in text:
        text = text.replace(".", "").replace(",", ".")
    return round(float(text), 2)


def read_statement(upload: Any, sheet_name: str | int = 0) -> pd.DataFrame:
    filename = getattr(upload, "name", "arquivo.xlsx").lower()
    if filename.endswith(".csv"):
        upload.seek(0)
        try:
            frame = pd.read_csv(upload, sep=None, engine="python", dtype=str)
        except UnicodeDecodeError:
            upload.seek(0)
            frame = pd.read_csv(upload, sep=None, engine="python", dtype=str, encoding="latin-1")
    else:
        upload.seek(0)
        frame = pd.read_excel(upload, sheet_name=sheet_name)
    return frame


def read_erp_report(upload: Any) -> pd.DataFrame:
    """Extract open receivables from the ERP's customer-grouped legacy XLS report."""
    try:
        import xlrd
    except ImportError as error:
        raise RuntimeError("Para importar o relatório .xls do ERP, instale a dependência xlrd do requirements.txt.") from error

    upload.seek(0)
    raw_bytes = upload.getvalue() if hasattr(upload, "getvalue") else upload.read()
    try:
        book = xlrd.open_workbook(file_contents=raw_bytes, formatting_info=True)
    except Exception as error:
        raise ValueError(f"Não foi possível abrir o arquivo .xls do ERP: {error}") from error
    if not book.nsheets:
        raise ValueError("O arquivo do ERP não contém planilhas.")
    sheet = book.sheet_by_index(0)

    def cell_value(row_index: int, column_index: int) -> Any:
        cell = sheet.cell(row_index, column_index)
        if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
            return ""
        if cell.ctype == xlrd.XL_CELL_DATE:
            return xlrd.xldate.xldate_as_datetime(cell.value, book.datemode).date()
        if cell.ctype == xlrd.XL_CELL_NUMBER:
            number = float(cell.value)
            if number.is_integer():
                text = str(int(number))
                try:
                    fmt_key = book.xf_list[cell.xf_index].format_key
                    number_format = book.format_map[fmt_key].format_str
                    if re.fullmatch(r"0+", number_format):
                        text = text.zfill(len(number_format))
                except (AttributeError, IndexError, KeyError, TypeError):
                    pass
                return text
            return number
        return str(cell.value).strip()

    def header_key(value: Any) -> str:
        text = unicodedata.normalize("NFKD", str(value)).encode("ascii", "ignore").decode("ascii")
        return re.sub(r"[^A-Z0-9]", "", text.upper())

    fields = {
        "invoice": {"DUPLICATA"},
        "emp": {"EMP"},
        "registration": {"DTCAD", "DATACADASTRO"},
        "due": {"DTVENC", "DATAVENCIMENTO"},
        "amount": {"VRDUPLIC", "VALORDUPLICATA"},
    }
    current_columns: dict[str, int] | None = None
    customer_name = ""
    customer_code = ""
    customer_groups = 0
    compatible_detail_rows = 0
    records: list[dict[str, Any]] = []

    for row_index in range(sheet.nrows):
        values = [cell_value(row_index, col) for col in range(sheet.ncols)]
        normalized = [header_key(value) for value in values]
        found = {
            field: next((index for index, value in enumerate(normalized) if value in accepted), None)
            for field, accepted in fields.items()
        }
        if all(found[field] is not None for field in ("invoice", "emp", "due", "amount")):
            current_columns = {field: int(index) for field, index in found.items() if index is not None}
            continue
        if current_columns is None:
            continue

        invoice_value = values[current_columns["invoice"]]
        due_value = values[current_columns["due"]]
        amount_value = values[current_columns["amount"]]
        emp_value = values[current_columns["emp"]]
        registration_value = values[current_columns["registration"]] if "registration" in current_columns else ""
        invoice_text = str(invoice_value).strip() if invoice_value != "" else ""
        parsed_due: date | None = None
        if isinstance(due_value, datetime):
            parsed_due = due_value.date()
        elif isinstance(due_value, date):
            parsed_due = due_value
        elif due_value != "":
            parsed = pd.to_datetime(due_value, dayfirst=True, errors="coerce")
            if not pd.isna(parsed):
                parsed_due = parsed.date()

        parsed_registration: date | None = None
        if isinstance(registration_value, datetime):
            parsed_registration = registration_value.date()
        elif isinstance(registration_value, date):
            parsed_registration = registration_value
        elif registration_value != "":
            parsed = pd.to_datetime(registration_value, dayfirst=True, errors="coerce")
            if not pd.isna(parsed):
                parsed_registration = parsed.date()

        if invoice_text and parsed_due and amount_value != "":
            compatible_detail_rows += 1
            try:
                amount = _parse_amount(amount_value)
            except ValueError:
                amount = -1
            if customer_name and amount >= 0:
                emp_code = str(emp_value).strip() if emp_value != "" else ""
                if emp_code.isdigit() and len(emp_code) < 3:
                    emp_code = emp_code.zfill(3)
                records.append({
                    "Cliente": customer_name,
                    "Código da empresa": customer_code,
                    "EMP": emp_code,
                    "Duplicata": invoice_text,
                    "Data de cadastro": parsed_registration,
                    "Vencimento": parsed_due,
                    "Valor da duplicata": amount,
                })
            continue

        nonempty = [(index, value) for index, value in enumerate(values) if value != ""]
        if not nonempty:
            continue
        if any("TOTALCLIENTE" in header_key(value) for _index, value in nonempty):
            continue
        code_candidates = [
            (index, str(value).strip())
            for index, value in nonempty
            if str(value).strip().isdigit() and 4 <= len(str(value).strip()) <= 12
        ]
        if code_candidates:
            code_index, first_text = code_candidates[0]
            candidate_name = next((
                str(value).strip()
                for index, value in nonempty
                if index > code_index
                and isinstance(value, str)
                and re.search(r"[A-Za-zÀ-ÿ]", value)
                and not header_key(value).startswith(("LIMCRED", "TELEFONE", "TOTALCLIENTE"))
            ), "")
            if candidate_name:
                customer_code = first_text.zfill(8) if len(first_text) < 8 else first_text
                customer_name = candidate_name
                customer_groups += 1

    if not records:
        header_state = "encontrado" if current_columns else "não reconhecido"
        raise ValueError(
            "Não encontrei títulos no relatório. "
            f"Cabeçalho tabular: {header_state}; grupos de clientes identificados: {customer_groups}; "
            f"linhas com vencimento e valor: {compatible_detail_rows}. "
            "Confira se o arquivo é o relatório padrão 'Títulos a Receber - Opção: por cliente'."
        )
    return pd.DataFrame(records, columns=["Cliente", "Código da empresa", "EMP", "Duplicata", "Data de cadastro", "Vencimento", "Valor da duplicata"])


def erp_report_xlsx_bytes(frame: pd.DataFrame) -> bytes:
    """Write extracted ERP rows to a clean, flat workbook for review and import."""
    from io import BytesIO

    columns = ["Cliente", "Código da empresa", "EMP", "Duplicata", "Data de cadastro", "Vencimento", "Valor da duplicata"]
    frame = frame.copy()
    if "Data de cadastro" not in frame.columns:
        frame["Data de cadastro"] = None
    missing = [column for column in columns if column not in frame.columns]
    if missing:
        raise ValueError(f"A preparação não contém as colunas esperadas: {', '.join(missing)}.")
    if frame.empty:
        raise ValueError("Não há títulos para colocar na planilha estruturada.")

    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Titulos"
    sheet.append(columns)
    for row in frame[columns].itertuples(index=False, name=None):
        sheet.append(list(row))
        excel_row = sheet.max_row
        sheet.cell(excel_row, 5).number_format = "dd/mm/yyyy"
        sheet.cell(excel_row, 6).number_format = "dd/mm/yyyy"
        sheet.cell(excel_row, 7).number_format = "#,##0.00"
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    for column, width in {"A": 42, "B": 20, "C": 10, "D": 22, "E": 18, "F": 16, "G": 20}.items():
        sheet.column_dimensions[column].width = width
    output = BytesIO()
    workbook.save(output)
    return output.getvalue()


def read_prepared_erp(upload: Any) -> pd.DataFrame:
    """Read the flat ERP workbook produced by erp_report_xlsx_bytes."""
    frame = read_statement(upload)
    required = ["Cliente", "Código da empresa", "EMP", "Duplicata", "Vencimento", "Valor da duplicata"]
    missing = [column for column in required if column not in frame.columns]
    if missing:
        raise ValueError(f"Esta planilha não está no formato estruturado do ERP. Faltam: {', '.join(missing)}.")
    columns = ["Cliente", "Código da empresa", "EMP", "Duplicata"]
    if "Data de cadastro" in frame.columns:
        columns.append("Data de cadastro")
    columns.extend(["Vencimento", "Valor da duplicata"])
    return frame[columns].dropna(how="all").copy()


def split_cash_titles(frame: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    """Separate titles registered on their due date (assumed cash payments)."""
    if "Data de cadastro" not in frame.columns or "Vencimento" not in frame.columns:
        return frame.copy(), frame.iloc[0:0].copy()
    registered = pd.to_datetime(frame["Data de cadastro"], dayfirst=True, errors="coerce")
    due = pd.to_datetime(frame["Vencimento"], dayfirst=True, errors="coerce")
    cash_mask = registered.notna() & due.notna() & registered.dt.date.eq(due.dt.date)
    return frame.loc[~cash_mask].copy(), frame.loc[cash_mask].copy()


def record_cash_titles(
    frame: pd.DataFrame,
    import_date: date | None = None,
    db_path: Path | str = DB_PATH,
) -> dict[str, int]:
    """Remember cash-at-sight titles and hide any previously imported copies from collection."""
    import_date = import_date or date.today()
    if frame.empty:
        return {"excluded": 0, "removed_from_queue": 0}
    required = ["Cliente", "Duplicata", "Data de cadastro", "Vencimento", "Valor da duplicata"]
    missing = [column for column in required if column not in frame.columns]
    if missing:
        raise ValueError(f"Não foi possível registrar os títulos à vista. Faltam: {', '.join(missing)}.")
    _eligible, cash_rows = split_cash_titles(frame)
    recorded = removed_from_queue = 0
    now = datetime.now().isoformat(timespec="seconds")
    with connect(db_path) as db:
        for row in cash_rows.to_dict("records"):
            customer = str(row.get("Cliente", "")).strip()
            invoice = str(row.get("Duplicata", "")).strip()
            raw_customer_code = row.get("Código da empresa", "")
            raw_emp_code = row.get("EMP", "")
            customer_code = "" if pd.isna(raw_customer_code) else str(raw_customer_code).strip()
            emp_code = "" if pd.isna(raw_emp_code) else str(raw_emp_code).strip()
            if customer_code.endswith(".0") and customer_code[:-2].isdigit():
                customer_code = customer_code[:-2]
            if emp_code.endswith(".0") and emp_code[:-2].isdigit():
                emp_code = emp_code[:-2]
            registration = pd.to_datetime(row["Data de cadastro"], dayfirst=True, errors="coerce")
            due = pd.to_datetime(row["Vencimento"], dayfirst=True, errors="coerce")
            if not customer or not invoice or pd.isna(registration) or pd.isna(due):
                continue
            registration_date = registration.date().isoformat()
            due_date = due.date().isoformat()
            amount = _parse_amount(row["Valor da duplicata"])
            db.execute(
                "INSERT INTO cash_payment_exclusions(customer, customer_code, emp_code, source_invoice_number, registration_date, due_date, amount, first_detected, last_detected) "
                "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?) ON CONFLICT(customer, customer_code, emp_code, source_invoice_number, due_date) "
                "DO UPDATE SET registration_date=excluded.registration_date, amount=excluded.amount, last_detected=excluded.last_detected",
                (customer, customer_code, emp_code, invoice, registration_date, due_date, amount, import_date.isoformat(), import_date.isoformat()),
            )
            identity = db.execute(
                "SELECT invoice_key FROM invoice_identity_map WHERE customer=? AND customer_code=? AND emp_code=? AND source_invoice_number=? AND due_date=?",
                (customer, customer_code, emp_code, invoice, due_date),
            ).fetchone()
            existing_key = identity["invoice_key"] if identity else invoice
            existing_rows = db.execute(
                "SELECT invoice_number, status FROM invoices WHERE invoice_number=? AND customer=? AND due_date=?",
                (existing_key, customer, due_date),
            ).fetchall()
            for existing in existing_rows:
                if existing["status"] == "Aberto":
                    db.execute("UPDATE invoices SET status='À vista', updated_at=? WHERE invoice_number=?", (now, existing["invoice_number"]))
                    _log(db, existing["invoice_number"], "Título à vista excluído", f"{customer} · duplicata {invoice}: data de cadastro igual ao vencimento ({due_date}); removido da fila de cobrança.", import_date)
                    removed_from_queue += 1
            recorded += 1
        if recorded:
            _log(db, None, "Títulos à vista identificados", f"{recorded} título(s) com data de cadastro igual ao vencimento foram separados e não importados para cobrança.", import_date)
    return {"excluded": recorded, "removed_from_queue": removed_from_queue}


def _statement_records(
    frame: pd.DataFrame,
    columns: dict[str, str],
    allow_empty: bool = False,
) -> list[tuple[str, str, str, float, str, str]]:
    required = {"customer", "invoice", "due", "amount"}
    allowed = required | {"customer_code", "emp_code"}
    if not required.issubset(columns) or set(columns) - allowed:
        raise ValueError("Mapeie cliente, duplicata, vencimento e valor; os códigos da empresa e EMP são opcionais.")
    missing = [column for column in columns.values() if column not in frame.columns]
    if missing:
        raise ValueError(f"Colunas não encontradas: {', '.join(missing)}")
    source_columns = [columns["customer"], columns["invoice"], columns["due"], columns["amount"]]
    source_columns.extend(columns[key] for key in ("customer_code", "emp_code") if key in columns)
    source = frame[source_columns].copy()
    source.columns = ["customer", "invoice", "due", "amount", *[key for key in ("customer_code", "emp_code") if key in columns]]
    source = source.dropna(how="all")
    records = []
    seen = set()
    for row_number, row in source.iterrows():
        customer = str(row["customer"]).strip()
        invoice = str(row["invoice"]).strip()
        if not customer or customer.lower() == "nan" or not invoice or invoice.lower() == "nan":
            raise ValueError(f"Cliente ou número da duplicata vazio na linha {row_number + 2}.")
        raw_due = row["due"]
        if isinstance(raw_due, (date, datetime, pd.Timestamp)):
            due_date = raw_due.date() if hasattr(raw_due, "date") else raw_due
        elif isinstance(raw_due, str) and len(raw_due.strip()) >= 10 and raw_due.strip()[4:5] == "-":
            try:
                due_date = date.fromisoformat(raw_due.strip()[:10])
            except ValueError:
                due_date = None
        else:
            parsed = pd.to_datetime(raw_due, dayfirst=True, errors="coerce")
            due_date = None if pd.isna(parsed) else parsed.date()
        if due_date is None:
            raise ValueError(f"Data de vencimento inválida na duplicata {invoice}.")
        customer_code = "" if "customer_code" not in row or pd.isna(row.get("customer_code")) else str(row.get("customer_code")).strip()
        emp_code = "" if "emp_code" not in row or pd.isna(row.get("emp_code")) else str(row.get("emp_code")).strip()
        if customer_code.endswith(".0") and customer_code[:-2].isdigit():
            customer_code = customer_code[:-2]
        if emp_code.endswith(".0") and emp_code[:-2].isdigit():
            emp_code = emp_code[:-2]
        identity = (customer, customer_code, invoice, due_date.isoformat(), emp_code)
        if identity in seen:
            raise ValueError(
                f"Duplicata repetida com o mesmo vencimento na linha {row_number + 2}: "
                f"{invoice} ({due_date.strftime('%d/%m/%Y')})."
            )
        seen.add(identity)
        amount = _parse_amount(row["amount"])
        if amount < 0:
            raise ValueError(f"Valor negativo na duplicata {invoice}.")
        records.append((customer, invoice, due_date.isoformat(), amount, customer_code, emp_code))
    if not records and not allow_empty:
        raise ValueError("O arquivo não contém duplicatas para importar.")
    return records


def _resolve_statement_identities(
    records: list[tuple[str, str, str, float, str, str]],
    db: sqlite3.Connection,
    persist: bool = False,
) -> list[tuple[str, str, str, float, str, str]]:
    """Give repeated ERP/bank invoice numbers stable keys by customer, due date and ERP codes."""
    stored = {
        (row["customer"], row["customer_code"], row["source_invoice_number"], row["due_date"], row["emp_code"]): row["invoice_key"]
        for row in db.execute("SELECT customer, customer_code, source_invoice_number, due_date, emp_code, invoice_key FROM invoice_identity_map")
    }
    existing_invoices = {
        row["invoice_number"]: row
        for row in db.execute("SELECT invoice_number, customer, customer_code, emp_code, due_date FROM invoices")
    }
    identities_by_source: dict[str, set[tuple[str, str, str, str]]] = {}
    for customer, source_number, due, _amount, customer_code, emp_code in records:
        identities_by_source.setdefault(source_number, set()).add((customer, customer_code, due, emp_code))

    mapped_sources = {identity[2] for identity in stored}
    collision_sources = set()
    for source_number, identities in identities_by_source.items():
        existing = existing_invoices.get(source_number)
        if (
            len(identities) > 1
            or source_number in mapped_sources
            or (existing is not None and any(
                (customer, customer_code, emp_code) != (existing["customer"], existing["customer_code"], existing["emp_code"])
                for customer, customer_code, _due, emp_code in identities
            ))
        ):
            collision_sources.add(source_number)

    assigned: dict[tuple[str, str, str, str, str], str] = dict(stored)
    occupied_keys = set(existing_invoices)
    for source_number, identities in identities_by_source.items():
        for customer, customer_code, due, emp_code in sorted(identities, key=lambda item: (item[2], item[0], item[1], item[3])):
            new_identity = (customer, customer_code, source_number, due, emp_code)
            compatible_keys = {
                key
                for identity, key in stored.items()
                if identity[0] == customer and identity[2] == source_number and identity[3] == due
            }
            legacy_key = stored.get((customer, "", source_number, due, ""))
            if not legacy_key and len(compatible_keys) == 1:
                legacy_key = next(iter(compatible_keys))
            if new_identity not in assigned and legacy_key in existing_invoices and legacy_key not in assigned.values():
                assigned[new_identity] = legacy_key
    for source_number in sorted(collision_sources):
        identities = sorted(identities_by_source[source_number], key=lambda item: (item[2], item[0], item[1], item[3]))
        existing = existing_invoices.get(source_number)
        unmapped = [identity for identity in identities if (*identity[:2], source_number, identity[2], identity[3]) not in assigned]

        # Keep an existing record attached to its matching due date where possible.
        if existing is not None and unmapped and source_number not in assigned.values():
            exact = next((identity for identity in unmapped if identity[:3] == (existing["customer"], existing["customer_code"], existing["due_date"])), None)
            exact = exact or next((identity for identity in unmapped if (identity[0], identity[2]) == (existing["customer"], existing["due_date"])), None)
            if exact:
                assigned[(exact[0], exact[1], source_number, exact[2], exact[3])] = source_number
                occupied_keys.add(source_number)
                unmapped.remove(exact)
        elif existing is None and unmapped and source_number not in assigned.values() and not any(
            (*identity[:2], source_number, identity[2], identity[3]) in assigned for identity in identities
        ):
            first = unmapped.pop(0)
            assigned[(first[0], first[1], source_number, first[2], first[3])] = source_number
            occupied_keys.add(source_number)

        for customer, customer_code, due, emp_code in unmapped:
            due_label = due
            candidate = f"{source_number} (venc. {due_label}; EMP {emp_code or 's/c'})"
            owner = next(
                (identity for identity, key in assigned.items() if key == candidate),
                None,
            )
            identity = (customer, customer_code, source_number, due, emp_code)
            if candidate in occupied_keys and owner != identity:
                candidate = f"{source_number} (venc. {due_label}; {customer_code or customer})"
            if candidate in occupied_keys and owner != identity:
                suffix = hashlib.sha1(f"{customer}|{customer_code}|{source_number}|{due}|{emp_code}".encode("utf-8")).hexdigest()[:8]
                candidate = f"{source_number} (venc. {due_label}; {suffix})"
            assigned[identity] = candidate
            occupied_keys.add(candidate)

    resolved = []
    new_mappings = []
    for customer, source_number, due, amount, customer_code, emp_code in records:
        identity = (customer, customer_code, source_number, due, emp_code)
        if source_number in collision_sources:
            invoice_key = assigned[identity]
            new_mappings.append((customer, customer_code, source_number, due, emp_code, invoice_key))
        else:
            invoice_key = assigned.get(identity, source_number)
        resolved.append((customer, invoice_key, due, amount, customer_code, emp_code))
    if persist and new_mappings:
        db.executemany(
            "INSERT OR IGNORE INTO invoice_identity_map(customer, customer_code, source_invoice_number, due_date, emp_code, invoice_key) VALUES (?, ?, ?, ?, ?, ?)",
            new_mappings,
        )
    return resolved


def _settled_agreement_invoices(db: sqlite3.Connection) -> set[str]:
    """Boletos de acordos quitados: continuam no relatório até a baixa no ERP, mas não são cobrados."""
    return {
        row["invoice_number"]
        for row in db.execute(
            "SELECT DISTINCT ni.invoice_number FROM negotiation_invoices ni "
            "JOIN negotiations n ON n.id=ni.negotiation_id WHERE n.agreement_status='Concluído'"
        )
    }


def preview_statement(
    frame: pd.DataFrame,
    columns: dict[str, str],
    import_date: date | None = None,
    db_path: Path | str = DB_PATH,
    file_hash: str | None = None,
    reconcile_missing: bool = True,
    ignored_frame: pd.DataFrame | None = None,
) -> dict[str, Any]:
    """Preview reconciliation effects without changing operational records."""
    import_date = import_date or date.today()
    records = _statement_records(frame, columns, allow_empty=True)
    if file_hash is None:
        file_hash = hashlib.sha256(pd.util.hash_pandas_object(frame, index=True).values.tobytes()).hexdigest()
    preview: dict[str, Any] = {"duplicate": False, "added": [], "updated": [], "reopened": [], "paid": [], "awaiting_erp": [], "rows": len(records)}
    with connect(db_path) as db:
        already = db.execute(
            "SELECT 1 FROM import_batches WHERE import_date = ? AND file_hash = ?",
            (import_date.isoformat(), file_hash),
        ).fetchone()
        if already:
            preview["duplicate"] = True
            if not reconcile_missing:
                return preview
        records = _resolve_statement_identities(records, db)
        existing_rows = {
            row["invoice_number"]: row
            for row in db.execute("SELECT * FROM invoices")
        }
        source_numbers = {
            row["invoice_key"]: row["source_invoice_number"]
            for row in db.execute("SELECT invoice_key, source_invoice_number FROM invoice_identity_map")
        }
        # Boletos de acordo quebrado continuam baixados no banco: a dívida passou a ser o saldo do acordo.
        active_agreements = {
            row["invoice_number"]
            for row in db.execute(
                "SELECT DISTINCT ni.invoice_number FROM negotiation_invoices ni "
                "JOIN negotiations n ON n.id=ni.negotiation_id WHERE n.agreement_status IN ('Ativo', 'Quebrado')"
            )
        }
        settled_agreements = _settled_agreement_invoices(db)
        current = {record[1] for record in records}
        if ignored_frame is not None and not ignored_frame.empty:
            ignored_records = _statement_records(ignored_frame, columns, allow_empty=True)
            ignored_records = _resolve_statement_identities(ignored_records, db)
            current.update(record[1] for record in ignored_records)
        for customer, invoice, due, amount, customer_code, emp_code in records:
            existing = existing_rows.get(invoice)
            item = {"Cliente": customer, "Código da empresa": customer_code, "EMP": emp_code, "Duplicata": invoice, "Vencimento": due, "Valor": amount}
            if existing is None:
                preview["added"].append(item)
                continue
            manually_paid = existing["status"] == "Pago" and bool(existing["manual_paid"])
            settled = existing["status"] == "Pago" and invoice in settled_agreements
            if settled:
                preview["awaiting_erp"].append({**item, "Duplicata": source_numbers.get(invoice, invoice)})
            new_status = "Pago" if manually_paid or settled else ("Negociado" if invoice in active_agreements else "Aberto")
            if existing["status"] != new_status and new_status == "Aberto":
                preview["reopened"].append(item)
            elif (existing["customer"], existing["amount"], existing["due_date"], existing["customer_code"], existing["emp_code"]) != (customer, amount, due, customer_code, emp_code):
                preview["updated"].append(item)
        for invoice, existing in existing_rows.items():
            if reconcile_missing and existing["status"] == "Aberto" and not existing["manual_entry"] and invoice not in current:
                preview["paid"].append({
                    "Cliente": existing["customer"],
                    "Código da empresa": existing["customer_code"],
                    "EMP": existing["emp_code"],
                    "Duplicata": source_numbers.get(invoice, invoice),
                    "Vencimento": existing["due_date"],
                    "Valor": existing["amount"],
                })
    return preview


def import_statement(
    frame: pd.DataFrame,
    columns: dict[str, str],
    filename: str,
    import_date: date | None = None,
    db_path: Path | str = DB_PATH,
    file_hash: str | None = None,
    reconcile_missing: bool = True,
) -> dict[str, Any]:
    import_date = import_date or date.today()
    records = _statement_records(frame, columns, allow_empty=True)

    if file_hash is None:
        file_hash = hashlib.sha256(pd.util.hash_pandas_object(frame, index=True).values.tobytes()).hexdigest()
    added = updated = reopened = paid = 0
    with connect(db_path) as db:
        already = db.execute(
            "SELECT 1 FROM import_batches WHERE import_date = ? AND file_hash = ?",
            (import_date.isoformat(), file_hash),
        ).fetchone()
        if already:
            return {"duplicate": True, "added": 0, "updated": 0, "paid": 0, "reopened": 0, "rows": len(records)}
        for customer, source_invoice, due, _amount, customer_code, emp_code in records:
            db.execute(
                "DELETE FROM cash_payment_exclusions WHERE customer=? AND customer_code=? AND emp_code=? AND source_invoice_number=? AND due_date=?",
                (customer, customer_code, emp_code, source_invoice, due),
            )
        records = _resolve_statement_identities(records, db, persist=True)
        prior_open = {
            row["invoice_number"]
            for row in db.execute("SELECT invoice_number FROM invoices WHERE status='Aberto' AND manual_entry=0")
        }
        settled_agreements = _settled_agreement_invoices(db)
        current = {record[1] for record in records}
        now = datetime.now().isoformat(timespec="seconds")
        for customer, invoice, due, amount, customer_code, emp_code in records:
            existing = db.execute("SELECT * FROM invoices WHERE invoice_number = ?", (invoice,)).fetchone()
            if existing is None:
                db.execute(
                    "INSERT INTO invoices(invoice_number, customer, customer_code, emp_code, amount, due_date, status, first_seen, last_seen, updated_at) "
                    "VALUES (?, ?, ?, ?, ?, ?, 'Aberto', ?, ?, ?)",
                    (invoice, customer, customer_code, emp_code, amount, due, import_date.isoformat(), import_date.isoformat(), now),
                )
                _log(db, invoice, "Duplicata importada", f"Cliente {customer}; valor {currency_label(amount)}; vencimento {due}.", import_date)
                added += 1
            else:
                active_agreement = db.execute(
                    "SELECT 1 FROM negotiation_invoices ni JOIN negotiations n ON n.id=ni.negotiation_id "
                    "WHERE ni.invoice_number=? AND n.agreement_status IN ('Ativo', 'Quebrado') LIMIT 1",
                    (invoice,),
                ).fetchone()
                manual_payment_confirmed = existing["status"] == "Pago" and bool(existing["manual_paid"])
                settled = existing["status"] == "Pago" and invoice in settled_agreements
                new_status = "Pago" if manual_payment_confirmed or settled else ("Negociado" if active_agreement else "Aberto")
                if existing["status"] != new_status and new_status == "Aberto":
                    _log(db, invoice, "Duplicata reaberta", "Duplicata reapareceu em novo extrato.", import_date)
                    reopened += 1
                elif (existing["customer"], existing["amount"], existing["due_date"]) != (customer, amount, due):
                    _log(db, invoice, "Dados atualizados", f"Cliente {customer}; valor {currency_label(amount)}; vencimento {due}.", import_date)
                    updated += 1
                db.execute(
                    "UPDATE invoices SET customer=?, customer_code=COALESCE(NULLIF(?, ''), customer_code), emp_code=COALESCE(NULLIF(?, ''), emp_code), amount=?, due_date=?, status=?, manual_paid=CASE WHEN ? THEN manual_paid ELSE 0 END, manual_entry=0, last_seen=?, updated_at=? WHERE invoice_number=?",
                    (customer, customer_code, emp_code, amount, due, new_status, int(manual_payment_confirmed), import_date.isoformat(), now, invoice),
                )
            db.execute(
                "INSERT INTO customers(customer, email, updated_at) VALUES (?, '', ?) ON CONFLICT(customer) DO NOTHING",
                (customer, now),
            )
        if reconcile_missing:
            for invoice in prior_open - current:
                db.execute("UPDATE invoices SET status='Pago', updated_at=? WHERE invoice_number=?", (now, invoice))
                _log(db, invoice, "Marcada como paga", "Duplicata não apareceu no relatório importado.", import_date)
                paid += 1
        db.execute(
            "INSERT INTO import_batches(import_date, file_hash, filename, rows_seen, created_at) VALUES (?, ?, ?, ?, ?)",
            (import_date.isoformat(), file_hash, filename, len(records), now),
        )
        operation = "Conciliação e importação concluídas" if reconcile_missing else "Importação sem conciliação concluída"
        _log(db, None, operation, f"{filename}: {len(records)} duplicatas; {paid} marcadas como pagas.", import_date)
    return {"duplicate": False, "added": added, "updated": updated, "paid": paid, "reopened": reopened, "rows": len(records)}


def reconcile_statement(
    frame: pd.DataFrame,
    columns: dict[str, str],
    filename: str,
    reconcile_date: date | None = None,
    db_path: Path | str = DB_PATH,
) -> dict[str, int]:
    """Dá baixa nos boletos que saíram do relatório completo do ERP."""
    reconcile_date = reconcile_date or date.today()
    records = _statement_records(frame, columns, allow_empty=True)
    paid = 0
    with connect(db_path) as db:
        records = _resolve_statement_identities(records, db, persist=True)
        current = {record[1] for record in records}
        # Boletos avulsos não constam no ERP: a ausência deles não indica pagamento.
        prior_open = {row["invoice_number"] for row in db.execute("SELECT invoice_number FROM invoices WHERE status='Aberto' AND manual_entry=0")}
        now = datetime.now().isoformat(timespec="seconds")
        for invoice in prior_open - current:
            db.execute("UPDATE invoices SET status='Pago', updated_at=? WHERE invoice_number=?", (now, invoice))
            _log(db, invoice, "Marcada como paga", f"Não constou no relatório completo do ERP na conciliação: {filename}.", reconcile_date)
            paid += 1
        _log(db, None, "Conciliação com o ERP concluída", f"{filename}: {len(current)} títulos conferidos; {paid} ausentes marcados como pagos.", reconcile_date)
    return {"checked": len(current), "paid": paid}


def add_manual_invoices(
    frame: pd.DataFrame,
    columns: dict[str, str],
    filename: str = "Cadastro avulso",
    db_path: Path | str = DB_PATH,
) -> dict[str, int]:
    """Add or reopen selected invoices without treating omitted invoices as paid."""
    records = _statement_records(frame, columns)
    added = reopened = unchanged = 0
    now = datetime.now().isoformat(timespec="seconds")
    with connect(db_path) as db:
        records = _resolve_statement_identities(records, db, persist=True)
        for customer, invoice, due, amount, customer_code, emp_code in records:
            existing = db.execute("SELECT * FROM invoices WHERE invoice_number=?", (invoice,)).fetchone()
            if existing is None:
                db.execute(
                    "INSERT INTO invoices(invoice_number, customer, customer_code, emp_code, amount, due_date, status, first_seen, last_seen, updated_at, manual_entry) "
                    "VALUES (?, ?, ?, ?, ?, ?, 'Aberto', ?, ?, ?, 1)",
                    (invoice, customer, customer_code, emp_code, amount, due, date.today().isoformat(), date.today().isoformat(), now),
                )
                _log(db, invoice, "Duplicata cadastrada manualmente", f"Origem: {filename}. Cliente {customer}; valor {currency_label(amount)}; vencimento {due}.", date.today())
                added += 1
            elif existing["status"] == "Pago":
                db.execute(
                    "UPDATE invoices SET customer=?, customer_code=COALESCE(NULLIF(?, ''), customer_code), emp_code=COALESCE(NULLIF(?, ''), emp_code), amount=?, due_date=?, status='Aberto', manual_paid=0, manual_entry=1, last_seen=?, updated_at=? WHERE invoice_number=?",
                    (customer, customer_code, emp_code, amount, due, date.today().isoformat(), now, invoice),
                )
                _log(db, invoice, "Duplicata reaberta manualmente", f"Origem: {filename}. Cliente {customer}; valor {currency_label(amount)}; vencimento {due}.", date.today())
                reopened += 1
            elif existing["status"] == "Aberto":
                if (existing["customer"], existing["amount"], existing["due_date"]) != (customer, amount, due):
                    db.execute(
                        "UPDATE invoices SET customer=?, customer_code=COALESCE(NULLIF(?, ''), customer_code), emp_code=COALESCE(NULLIF(?, ''), emp_code), amount=?, due_date=?, updated_at=? WHERE invoice_number=?",
                        (customer, customer_code, emp_code, amount, due, now, invoice),
                    )
                    _log(db, invoice, "Dados atualizados manualmente", f"Origem: {filename}. Cliente {customer}; valor {currency_label(amount)}; vencimento {due}.", date.today())
                unchanged += 1
            else:
                raise ValueError(f"A duplicata {invoice} está na situação {existing['status']} e não pode ser cadastrada como boleto avulso.")
            db.execute(
                "INSERT INTO customers(customer, email, updated_at) VALUES (?, '', ?) ON CONFLICT(customer) DO NOTHING",
                (customer, now),
            )
        _log(db, None, "Cadastro avulso concluído", f"{filename}: {len(records)} registros; {added} novos; {reopened} reabertos.", date.today())
    return {"added": added, "reopened": reopened, "unchanged": unchanged, "rows": len(records)}


def mark_invoice_paid_manually(
    invoice_number: str,
    reason: str,
    db_path: Path | str = DB_PATH,
    when: date | None = None,
) -> None:
    when = when or date.today()
    reason = str(reason).strip()
    if not reason:
        raise ValueError("Informe o motivo da baixa manual, por exemplo: pagamento por depósito confirmado.")
    with connect(db_path) as db:
        row = db.execute("SELECT status FROM invoices WHERE invoice_number=?", (invoice_number,)).fetchone()
        if not row or row["status"] != "Aberto":
            raise ValueError("Somente boletos em aberto podem receber baixa manual.")
        db.execute("UPDATE invoices SET status='Pago', manual_paid=1, updated_at=? WHERE invoice_number=?", (datetime.now().isoformat(timespec="seconds"), invoice_number))
        _log(db, invoice_number, "Marcada como paga manualmente", reason, when)


def invoices_frame(db_path: Path | str = DB_PATH) -> pd.DataFrame:
    with connect(db_path) as db:
        frame = pd.read_sql_query(
            "SELECT i.*, COALESCE(m.source_invoice_number, i.invoice_number) AS source_invoice_number, "
            "COALESCE(c.email, '') AS email FROM invoices i "
            "LEFT JOIN customers c ON c.customer=i.customer "
            "LEFT JOIN invoice_identity_map m ON m.invoice_key=i.invoice_number ORDER BY i.due_date, i.customer",
            db,
        )
    if frame.empty:
        return frame
    today = date.today()
    frame["dias_atraso"] = frame["due_date"].apply(lambda raw: max((today - date.fromisoformat(raw)).days, 0))
    frame["negativacao"] = frame.apply(
        lambda row: "Início do processo" if row["status"] == "Aberto" and row["dias_atraso"] >= 5 else "",
        axis=1,
    )
    return frame


def _period_bounds(period: str = "Todos", year: int | None = None, month: int | None = None) -> tuple[str, str] | None:
    """Return inclusive start and exclusive end dates for report filters."""
    if period == "Todos":
        return None
    if year is None:
        raise ValueError("Selecione o ano para filtrar o período.")
    if period == "Anual":
        return date(year, 1, 1).isoformat(), date(year + 1, 1, 1).isoformat()
    if period == "Mensal":
        if month is None or not 1 <= int(month) <= 12:
            raise ValueError("Selecione um mês válido para filtrar o período.")
        start = date(year, int(month), 1)
        end = date(year + (month == 12), 1 if month == 12 else month + 1, 1)
        return start.isoformat(), end.isoformat()
    raise ValueError("O período deve ser Todos, Mensal ou Anual.")


def _period_sql(date_column: str, bounds: tuple[str, str] | None) -> tuple[str, list[str]]:
    if bounds is None:
        return "", []
    return f" AND {date_column} >= ? AND {date_column} < ?", [bounds[0], bounds[1]]


def financial_indicators(
    db_path: Path | str = DB_PATH,
    as_of: date | None = None,
    period: str = "Todos",
    year: int | None = None,
    month: int | None = None,
) -> dict[str, float]:
    """Return KPI totals filtered by due date, event date, or agreement date."""
    as_of = as_of or date.today()
    today_iso = as_of.isoformat()
    bounds = _period_bounds(period, year, month)
    overdue_open_period, overdue_open_params = _period_sql("due_date", bounds)
    overdue_paid_period, overdue_paid_params = _period_sql("h.event_date", bounds)
    agreement_period, agreement_params = _period_sql("created_at", bounds)
    paid_installment_period, paid_installment_params = _period_sql("paid_at", bounds)
    overdue_installment_period, overdue_installment_params = _period_sql("due_date", bounds)
    pending_installment_period, pending_installment_params = _period_sql("due_date", bounds)
    broken_period, broken_params = _period_sql("broken_at", bounds)
    with connect(db_path) as db:
        overdue_open = db.execute(
            "SELECT COALESCE(SUM(amount), 0) FROM invoices WHERE status='Aberto' AND due_date < ?" + overdue_open_period,
            [today_iso, *overdue_open_params],
        ).fetchone()[0]
        if bounds is None:
            overdue_paid = db.execute(
                "SELECT COALESCE(SUM(i.amount), 0) FROM invoices i WHERE i.status='Pago' AND i.due_date < ? "
                "AND NOT EXISTS (SELECT 1 FROM negotiation_invoices ni JOIN negotiations n ON n.id=ni.negotiation_id "
                "WHERE ni.invoice_number=i.invoice_number AND n.agreement_status!='Cancelado')",
                (today_iso,),
            ).fetchone()[0]
        else:
            overdue_paid = db.execute(
                "SELECT COALESCE(SUM(i.amount), 0) FROM history h JOIN invoices i ON i.invoice_number=h.invoice_number "
                "WHERE h.event_type IN ('Marcada como paga', 'Marcada como paga manualmente') AND i.due_date < ? "
                "AND NOT EXISTS (SELECT 1 FROM negotiation_invoices ni JOIN negotiations n ON n.id=ni.negotiation_id "
                "WHERE ni.invoice_number=i.invoice_number AND n.agreement_status!='Cancelado')" + overdue_paid_period,
                [today_iso, *overdue_paid_params],
            ).fetchone()[0]
        agreement_total = db.execute(
            "SELECT COALESCE(SUM(total), 0) FROM negotiations WHERE agreement_status!='Cancelado'" + agreement_period,
            agreement_params,
        ).fetchone()[0]
        agreement_paid = db.execute(
            "SELECT COALESCE(SUM(p.amount), 0) FROM installments p JOIN negotiations n ON n.id=p.negotiation_id WHERE p.status='Paga' AND n.agreement_status!='Cancelado'" + paid_installment_period.replace("paid_at", "p.paid_at"),
            paid_installment_params,
        ).fetchone()[0]
        agreement_overdue = db.execute(
            "SELECT COALESCE(SUM(p.amount), 0) FROM installments p JOIN negotiations n ON n.id=p.negotiation_id WHERE p.status='Pendente' AND p.due_date < ? AND n.agreement_status NOT IN ('Cancelado', 'Quebrado')" + overdue_installment_period.replace("due_date", "p.due_date"),
            [today_iso, *overdue_installment_params],
        ).fetchone()[0]
        agreement_pending = db.execute(
            "SELECT COALESCE(SUM(p.amount), 0) FROM installments p JOIN negotiations n ON n.id=p.negotiation_id WHERE p.status='Pendente' AND p.due_date >= ? AND n.agreement_status NOT IN ('Cancelado', 'Quebrado')" + pending_installment_period.replace("due_date", "p.due_date"),
            [today_iso, *pending_installment_params],
        ).fetchone()[0]
        broken_balance = db.execute(
            "SELECT COALESCE(SUM(remaining_amount), 0) FROM negotiations WHERE agreement_status='Quebrado'" + broken_period,
            broken_params,
        ).fetchone()[0]
    return {
        "overdue_open": float(overdue_open),
        "overdue_paid": float(overdue_paid),
        "agreement_total": float(agreement_total),
        "agreement_paid": float(agreement_paid),
        "agreement_overdue": float(agreement_overdue),
        "agreement_pending": float(agreement_pending),
        "broken_balance": float(broken_balance),
    }


def aging_summary(
    db_path: Path | str = DB_PATH,
    as_of: date | None = None,
    period: str = "Todos",
    year: int | None = None,
    month: int | None = None,
) -> pd.DataFrame:
    as_of = as_of or date.today()
    bounds = _period_bounds(period, year, month)
    frame = invoices_frame(db_path)
    buckets = ["1–5 dias", "6–15 dias", "16–30 dias", "31–60 dias", "Mais de 60 dias"]
    if frame.empty:
        return pd.DataFrame({"Boletos": [0] * len(buckets), "Valor (R$)": [0.0] * len(buckets)}, index=pd.Index(buckets, name="Faixa de atraso"))
    overdue = frame[(frame["status"] == "Aberto") & (frame["due_date"] < as_of.isoformat())].copy()
    if bounds:
        overdue = overdue[(overdue["due_date"] >= bounds[0]) & (overdue["due_date"] < bounds[1])]
    overdue["dias_atraso"] = overdue["due_date"].apply(lambda raw: (as_of - date.fromisoformat(raw)).days)
    overdue["Faixa"] = pd.cut(overdue["dias_atraso"], bins=[0, 5, 15, 30, 60, float("inf")], labels=buckets, include_lowest=True)
    summary = overdue.groupby("Faixa", observed=False).agg(Boletos=("invoice_number", "count"), **{"Valor (R$)": ("amount", "sum")}).reindex(buckets, fill_value=0)
    summary.index.name = "Faixa de atraso"
    return summary


def top_overdue_customers(
    limit: int = 10,
    db_path: Path | str = DB_PATH,
    as_of: date | None = None,
    period: str = "Todos",
    year: int | None = None,
    month: int | None = None,
) -> pd.DataFrame:
    as_of = as_of or date.today()
    bounds = _period_bounds(period, year, month)
    frame = invoices_frame(db_path)
    if frame.empty:
        return pd.DataFrame(columns=["Cliente", "Boletos vencidos", "Valor vencido (R$)"])
    overdue = frame[(frame["status"] == "Aberto") & (frame["due_date"] < as_of.isoformat())]
    if bounds:
        overdue = overdue[(overdue["due_date"] >= bounds[0]) & (overdue["due_date"] < bounds[1])]
    return (
        overdue.groupby("customer", as_index=False)
        .agg(**{"Boletos vencidos": ("invoice_number", "count"), "Valor vencido (R$)": ("amount", "sum")})
        .rename(columns={"customer": "Cliente"})
        .sort_values("Valor vencido (R$)", ascending=False)
        .head(limit)
    )


def recovery_by_month(months: int = 12, db_path: Path | str = DB_PATH, as_of: date | None = None) -> pd.DataFrame:
    as_of = as_of or date.today()
    start_year, start_month = as_of.year, as_of.month
    for _ in range(months - 1):
        start_month -= 1
        if start_month == 0:
            start_month, start_year = 12, start_year - 1
    start = date(start_year, start_month, 1).isoformat()
    with connect(db_path) as db:
        records = pd.read_sql_query(
            "SELECT substr(h.event_date, 1, 7) AS month, i.amount AS amount, 'Boletos pagos' AS source "
            "FROM history h JOIN invoices i ON i.invoice_number=h.invoice_number "
            "WHERE h.event_type IN ('Marcada como paga', 'Marcada como paga manualmente') AND h.event_date >= ? "
            "UNION ALL "
            "SELECT substr(paid_at, 1, 7) AS month, amount, 'Parcelas de acordo' AS source FROM installments "
            "WHERE status='Paga' AND paid_at IS NOT NULL AND paid_at >= ?",
            db,
            params=(start, start),
        )
    month_keys = []
    year, month = start_year, start_month
    for _ in range(months):
        month_keys.append(f"{year:04d}-{month:02d}")
        month += 1
        if month == 13:
            month, year = 1, year + 1
    summary = records.pivot_table(index="month", columns="source", values="amount", aggfunc="sum", fill_value=0)
    summary = summary.reindex(month_keys, fill_value=0)
    for column in ("Boletos pagos", "Parcelas de acordo"):
        if column not in summary:
            summary[column] = 0.0
    summary.index.name = "Mês"
    return summary[["Boletos pagos", "Parcelas de acordo"]]


def agreement_status_summary(
    db_path: Path | str = DB_PATH,
    as_of: date | None = None,
    period: str = "Todos",
    year: int | None = None,
    month: int | None = None,
) -> pd.DataFrame:
    as_of = as_of or date.today()
    bounds = _period_bounds(period, year, month)
    period_clause, period_params = _period_sql("created_at", bounds)
    with connect(db_path) as db:
        agreements = pd.read_sql_query("SELECT id, client, total, agreement_status, remaining_amount FROM negotiations WHERE 1=1" + period_clause + " ORDER BY id", db, params=period_params)
        installments = pd.read_sql_query("SELECT p.negotiation_id, p.amount, p.due_date, p.status FROM installments p JOIN negotiations n ON n.id=p.negotiation_id WHERE n.agreement_status!='Cancelado'", db)
    columns = ["Situação", "Acordos", "Valor negociado (R$)", "Parcelas pagas (R$)", "Parcelas vencidas (R$)", "Saldo remanescente (R$)"]
    if agreements.empty:
        return pd.DataFrame(columns=columns)
    if installments.empty:
        agreements["Situação"] = agreements["agreement_status"].map(lambda value: value if value in ("Cancelado", "Quebrado") else "Sem parcelas")
        agreements["Parcelas pagas (R$)"] = 0.0
        agreements["Parcelas vencidas (R$)"] = 0.0
    else:
        installments["vencida"] = (installments["status"] == "Pendente") & (installments["due_date"] < as_of.isoformat())
        details = installments.groupby("negotiation_id").agg(
            pendentes=("status", lambda values: int((values == "Pendente").sum())),
            pagas=("status", lambda values: int((values == "Paga").sum())),
            total_parcelas=("status", "size"),
            pagas_valor=("amount", lambda values: float(values[installments.loc[values.index, "status"] == "Paga"].sum())),
            vencidas_valor=("amount", lambda values: float(values[installments.loc[values.index, "vencida"]].sum())),
        )
        agreements = agreements.join(details, on="id")
        agreements[["pendentes", "pagas", "total_parcelas", "pagas_valor", "vencidas_valor"]] = agreements[["pendentes", "pagas", "total_parcelas", "pagas_valor", "vencidas_valor"]].fillna(0)
        # No acordo quebrado, as parcelas pendentes já estão somadas no saldo remanescente.
        agreements.loc[agreements["agreement_status"] == "Quebrado", "vencidas_valor"] = 0
        agreements["Situação"] = agreements.apply(
            lambda row: row["agreement_status"] if row["agreement_status"] in ("Cancelado", "Quebrado") else "Com parcela vencida" if row["vencidas_valor"] > 0 else "Em dia" if row["pendentes"] > 0 else "Concluído",
            axis=1,
        )
        agreements["Parcelas pagas (R$)"] = agreements["pagas_valor"]
        agreements["Parcelas vencidas (R$)"] = agreements["vencidas_valor"]
    summary = agreements.groupby("Situação", as_index=False).agg(
        Acordos=("id", "count"),
        **{"Valor negociado (R$)": ("total", "sum"), "Parcelas pagas (R$)": ("Parcelas pagas (R$)", "sum"), "Parcelas vencidas (R$)": ("Parcelas vencidas (R$)", "sum"), "Saldo remanescente (R$)": ("remaining_amount", "sum")},
    )
    return summary[columns]


REPORT_TYPES = (
    "Boletos em aberto",
    "Boletos pagos",
    "Negociações",
    "Parcelas de acordos",
    "Saldos de acordos quebrados",
    "Histórico de contatos",
    "Atrasos por cliente",
    "Títulos à vista (não importados)",
)


def report_customer_options(db_path: Path | str = DB_PATH) -> list[str]:
    with connect(db_path) as db:
        rows = db.execute(
            "SELECT customer FROM customers UNION SELECT customer FROM invoices UNION SELECT customer FROM cash_payment_exclusions ORDER BY customer"
        ).fetchall()
    return [str(row[0]) for row in rows if row[0]]


def build_report_data(
    report_type: str,
    period: str = "Todos",
    year: int | None = None,
    month: int | None = None,
    customer: str | None = None,
    db_path: Path | str = DB_PATH,
    as_of: date | None = None,
) -> pd.DataFrame:
    """Build a printable table for one of the supported operational reports."""
    if report_type not in REPORT_TYPES:
        raise ValueError("Tipo de relatório não reconhecido.")
    as_of = as_of or date.today()
    bounds = _period_bounds(period, year, month)
    customer_filter = ""
    customer_params: list[Any] = []
    if customer and customer != "Todos os clientes":
        customer_column = {
            "Boletos em aberto": "i.customer",
            "Boletos pagos": "i.customer",
            "Negociações": "COALESCE(NULLIF(n.client, ''), i.customer)",
            "Parcelas de acordos": "COALESCE(NULLIF(n.client, ''), i.customer)",
            "Saldos de acordos quebrados": "n.client",
            "Histórico de contatos": "i.customer",
            "Atrasos por cliente": "i.customer",
            "Títulos à vista (não importados)": "customer",
        }[report_type]
        customer_filter = f" AND {customer_column}=?"
        customer_params.append(customer)

    if report_type == "Boletos em aberto":
        period_sql, period_params = _period_sql("i.due_date", bounds)
        query = (
            "SELECT i.customer AS Cliente, i.customer_code AS [Código da empresa], i.emp_code AS EMP, "
            "COALESCE(m.source_invoice_number, i.invoice_number) AS Duplicata, i.due_date AS Vencimento, "
            "i.amount AS Valor, i.email_count AS [E-mails enviados], COALESCE(c.email, '') AS [E-mails do cliente] "
            "FROM invoices i LEFT JOIN customers c ON c.customer=i.customer "
            "LEFT JOIN invoice_identity_map m ON m.invoice_key=i.invoice_number WHERE i.status='Aberto'"
            + period_sql + customer_filter + " ORDER BY i.due_date, i.customer, i.invoice_number"
        )
        with connect(db_path) as db:
            frame = pd.read_sql_query(query, db, params=[*period_params, *customer_params])
        frame["Dias em atraso"] = frame["Vencimento"].apply(lambda raw: max((as_of - date.fromisoformat(raw)).days, 0)) if not frame.empty else pd.Series(dtype="int64")
        frame["Alerta de negativação"] = ["Início do processo" if value >= 5 else "" for value in frame.get("Dias em atraso", [])]
        return frame[["Cliente", "Código da empresa", "EMP", "Duplicata", "Vencimento", "Valor", "Dias em atraso", "E-mails enviados", "E-mails do cliente", "Alerta de negativação"]]

    if report_type == "Títulos à vista (não importados)":
        period_sql, period_params = _period_sql("last_detected", bounds)
        query = (
            "SELECT last_detected AS [Importado em], customer AS Cliente, customer_code AS [Código da empresa], "
            "emp_code AS EMP, source_invoice_number AS Duplicata, registration_date AS [Data de cadastro], "
            "due_date AS Vencimento, amount AS Valor, first_detected AS [Primeira identificação], "
            "last_detected AS [Última identificação] FROM cash_payment_exclusions WHERE 1=1"
            + period_sql + customer_filter + " ORDER BY last_detected DESC, customer, source_invoice_number"
        )
        with connect(db_path) as db:
            return pd.read_sql_query(query, db, params=[*period_params, *customer_params])

    if report_type == "Boletos pagos":
        period_sql, period_params = _period_sql("h.event_date", bounds)
        query = (
            "SELECT h.event_date AS [Data do pagamento], i.customer AS Cliente, i.customer_code AS [Código da empresa], "
            "i.emp_code AS EMP, COALESCE(m.source_invoice_number, i.invoice_number) AS Duplicata, "
            "i.due_date AS [Vencimento original], i.amount AS Valor "
            "FROM history h JOIN invoices i ON i.invoice_number=h.invoice_number "
            "LEFT JOIN invoice_identity_map m ON m.invoice_key=i.invoice_number "
            "WHERE h.event_type IN ('Marcada como paga', 'Marcada como paga manualmente')" + period_sql + customer_filter +
            " ORDER BY h.event_date DESC, i.customer, i.invoice_number"
        )
        with connect(db_path) as db:
            return pd.read_sql_query(query, db, params=[*period_params, *customer_params])

    if report_type == "Negociações":
        period_sql, period_params = _period_sql("n.created_at", bounds)
        query = (
            "SELECT substr(n.created_at, 1, 10) AS [Data do acordo], COALESCE(NULLIF(n.client, ''), i.customer) AS Cliente, "
            "(SELECT COUNT(*) FROM negotiation_invoices ni WHERE ni.negotiation_id=n.id) AS Boletos, "
            "n.principal AS Principal, n.fine AS Multa, n.interest AS Juros, n.discount AS Desconto, "
            "n.total AS [Total acordado], n.entry_amount AS Entrada, n.installments AS [Parcelas do saldo], "
            "n.agreement_status AS Situação, n.contact_name AS Contato, n.contact_phone AS Telefone, n.contact_email AS [E-mail] "
            "FROM negotiations n LEFT JOIN invoices i ON i.invoice_number=n.invoice_number WHERE 1=1" + period_sql + customer_filter +
            " ORDER BY n.created_at DESC, Cliente"
        )
        with connect(db_path) as db:
            return pd.read_sql_query(query, db, params=[*period_params, *customer_params])

    if report_type == "Parcelas de acordos":
        period_sql, period_params = _period_sql("p.due_date", bounds)
        query = (
            "SELECT COALESCE(NULLIF(n.client, ''), i.customer) AS Cliente, substr(n.created_at, 1, 10) AS [Data do acordo], "
            "p.kind AS Tipo, CASE WHEN p.kind='Entrada' THEN 'Entrada' ELSE CAST(p.installment_number AS TEXT) END AS Parcela, "
            "p.amount AS [Valor da parcela], p.due_date AS Vencimento, p.status AS Situação, p.paid_at AS [Data do pagamento], "
            "n.contact_name AS Contato, n.contact_phone AS Telefone, n.contact_email AS [E-mail] "
            "FROM installments p JOIN negotiations n ON n.id=p.negotiation_id "
            "LEFT JOIN invoices i ON i.invoice_number=n.invoice_number WHERE 1=1" + period_sql + customer_filter +
            " ORDER BY p.due_date, Cliente, p.installment_number"
        )
        with connect(db_path) as db:
            return pd.read_sql_query(query, db, params=[*period_params, *customer_params])

    if report_type == "Saldos de acordos quebrados":
        period_sql, period_params = _period_sql("n.broken_at", bounds)
        with connect(db_path) as db:
            agreements = db.execute(
                "SELECT n.* FROM negotiations n WHERE n.agreement_status='Quebrado'" + period_sql + customer_filter +
                " ORDER BY n.broken_at DESC, n.client, n.id",
                [*period_params, *customer_params],
            ).fetchall()
            rows = []
            for agreement in agreements:
                invoices = db.execute(
                    "SELECT COALESCE(m.source_invoice_number, ni.invoice_number) AS number FROM negotiation_invoices ni "
                    "LEFT JOIN invoice_identity_map m ON m.invoice_key=ni.invoice_number WHERE ni.negotiation_id=? ORDER BY number",
                    (agreement["id"],),
                ).fetchall()
                installments = db.execute(
                    "SELECT * FROM installments WHERE negotiation_id=? ORDER BY installment_number", (agreement["id"],)
                ).fetchall()
                pending = [
                    f"{'Entrada' if item['kind'] == 'Entrada' else 'Parcela ' + str(item['installment_number'])}: "
                    f"{currency_label(item['amount'])}, venc. {date.fromisoformat(item['due_date']).strftime('%d/%m/%Y')}"
                    for item in installments if item["status"] == "Pendente"
                ]
                rows.append({
                    "Cliente": agreement["client"],
                    "Data do acordo": agreement["created_at"][:10],
                    "Data da quebra": agreement["broken_at"],
                    "Motivo": agreement["broken_reason"],
                    "Duplicatas": ", ".join(str(item["number"]) for item in invoices),
                    "Total acordado": agreement["total"],
                    "Valor pago": _money_round(sum(item["amount"] for item in installments if item["status"] == "Paga")),
                    "Parcelas pendentes": "\n".join(pending),
                    "Saldo remanescente": agreement["remaining_amount"],
                    "Contato": " · ".join(part for part in (agreement["contact_name"], agreement["contact_phone"], agreement["contact_email"]) if part),
                })
        return pd.DataFrame(rows, columns=[
            "Cliente", "Data do acordo", "Data da quebra", "Motivo", "Duplicatas", "Total acordado",
            "Valor pago", "Parcelas pendentes", "Saldo remanescente", "Contato",
        ])

    if report_type == "Histórico de contatos":
        period_sql, period_params = _period_sql("h.event_date", bounds)
        query = (
            "SELECT h.event_date AS Data, i.customer AS Cliente, h.invoice_number AS Duplicata, "
            "h.event_type AS Contato, h.details AS Detalhes FROM history h "
            "LEFT JOIN invoices i ON i.invoice_number=h.invoice_number "
            "WHERE h.event_type LIKE 'E-mail % registrado'" + period_sql + customer_filter +
            " ORDER BY h.event_date DESC, h.id DESC"
        )
        with connect(db_path) as db:
            return pd.read_sql_query(query, db, params=[*period_params, *customer_params])

    period_sql, period_params = _period_sql("i.due_date", bounds)
    query = (
        "SELECT i.customer AS Cliente, COUNT(*) AS Boletos, SUM(i.amount) AS [Valor vencido (R$)], "
        "MAX(CAST(julianday(?) - julianday(i.due_date) AS INTEGER)) AS [Maior atraso (dias)] "
        "FROM invoices i WHERE i.status='Aberto' AND i.due_date < ?" + period_sql + customer_filter +
        " GROUP BY i.customer ORDER BY SUM(i.amount) DESC, i.customer"
    )
    with connect(db_path) as db:
        return pd.read_sql_query(query, db, params=[as_of.isoformat(), as_of.isoformat(), *period_params, *customer_params])


def recovery_by_period(
    period: str = "Todos",
    year: int | None = None,
    month: int | None = None,
    db_path: Path | str = DB_PATH,
    as_of: date | None = None,
) -> pd.DataFrame:
    """Recovery chart: all history grouped by month, a year by month, or a month by day."""
    as_of = as_of or date.today()
    bounds = _period_bounds(period, year, month)
    date_params = list(bounds) if bounds else []
    with connect(db_path) as db:
        rows = pd.read_sql_query(
            "SELECT h.event_date AS recovery_date, i.amount AS amount, 'Boletos pagos' AS source "
            "FROM history h JOIN invoices i ON i.invoice_number=h.invoice_number "
            "WHERE h.event_type IN ('Marcada como paga', 'Marcada como paga manualmente') " + ("AND h.event_date <= ? " if period == "Todos" else "") +
            ("AND h.event_date >= ? AND h.event_date < ? " if bounds else "") +
            "UNION ALL SELECT p.paid_at AS recovery_date, p.amount AS amount, 'Parcelas de acordo' AS source "
            "FROM installments p WHERE p.status='Paga' AND p.paid_at IS NOT NULL " +
            ("AND p.paid_at <= ? " if period == "Todos" else "") +
            ("AND p.paid_at >= ? AND p.paid_at < ? " if bounds else ""),
            db,
            params=((([as_of.isoformat()] if period == "Todos" else []) + date_params) * 2),
        )
    if period == "Mensal":
        next_month = date(year + (month == 12), 1 if month == 12 else month + 1, 1)
        keys = [(date(year, month, 1) + timedelta(days=offset)).isoformat() for offset in range((next_month - date(year, month, 1)).days)]
        labels = keys
    elif period == "Anual":
        labels = [f"{year:04d}-{m:02d}" for m in range(1, 13)]
        keys = labels
    else:
        if rows.empty:
            keys = []
        else:
            first = min(date.fromisoformat(str(raw)[:10]) for raw in rows["recovery_date"].dropna())
            current = date(as_of.year, as_of.month, 1)
            cursor = date(first.year, first.month, 1)
            keys = []
            while cursor <= current:
                keys.append(cursor.strftime("%Y-%m"))
                cursor = date(cursor.year + (cursor.month == 12), 1 if cursor.month == 12 else cursor.month + 1, 1)
        labels = keys
    index_name = "Data" if period == "Mensal" else "Mês"
    if not keys:
        return pd.DataFrame(columns=["Boletos pagos", "Parcelas de acordo"], index=pd.Index([], name=index_name))
    if rows.empty:
        return pd.DataFrame(
            {"Boletos pagos": [0.0] * len(keys), "Parcelas de acordo": [0.0] * len(keys)},
            index=pd.Index(keys, name=index_name),
        )
    rows["period_key"] = rows["recovery_date"].astype(str).str[:10] if period == "Mensal" else rows["recovery_date"].astype(str).str[:7]
    summary = rows.pivot_table(index="period_key", columns="source", values="amount", aggfunc="sum", fill_value=0)
    summary = summary.reindex(keys, fill_value=0)
    for column in ("Boletos pagos", "Parcelas de acordo"):
        if column not in summary:
            summary[column] = 0.0
    summary.index.name = index_name
    return summary[["Boletos pagos", "Parcelas de acordo"]]


def report_pdf_bytes(
    report_type: str,
    frame: pd.DataFrame,
    period_label: str,
    db_path: Path | str = DB_PATH,
) -> bytes:
    """Render an on-demand landscape PDF report for the selected table."""
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import A4, landscape
        from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
        from reportlab.lib.units import mm
        from reportlab.platypus import Image as PDFImage, LongTable, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    except ImportError as error:
        raise RuntimeError("A biblioteca reportlab é necessária para exportar relatórios PDF.") from error
    from io import BytesIO

    buffer = BytesIO()
    company = str(get_setting("company_legal_name", db_path) or get_setting("company_name", db_path) or "Empresa")
    brand_color_raw = str(get_setting("brand_color", db_path) or "#2563EB")
    brand = colors.HexColor(brand_color_raw) if re.fullmatch(r"#[0-9A-Fa-f]{6}", brand_color_raw) else colors.HexColor("#2563EB")
    logo_path = str(get_setting("logo_path", db_path) or "")
    page_size = landscape(A4)
    doc = SimpleDocTemplate(buffer, pagesize=page_size, leftMargin=13 * mm, rightMargin=13 * mm, topMargin=13 * mm, bottomMargin=18 * mm, title=report_type, author=company)
    sample = getSampleStyleSheet()
    title_style = ParagraphStyle("ReportTitle", parent=sample["Title"], fontName="Helvetica-Bold", fontSize=16, leading=19, textColor=brand, alignment=0, spaceAfter=2 * mm)
    body_style = ParagraphStyle("ReportBody", parent=sample["BodyText"], fontName="Helvetica", fontSize=8, leading=10)
    small_style = ParagraphStyle("ReportSmall", parent=body_style, fontSize=6.5, leading=8, wordWrap="CJK")
    header_style = ParagraphStyle("ReportHeader", parent=small_style, fontName="Helvetica-Bold", textColor=colors.white)
    title = Paragraph(html.escape(report_type), title_style)
    logo_element: Any = ""
    if logo_path and Path(logo_path).is_file():
        try:
            logo_element = PDFImage(logo_path, width=15 * mm, height=15 * mm, kind="proportional", hAlign="RIGHT")
        except (OSError, ValueError):
            pass
    available_width = page_size[0] - 26 * mm
    header = Table([[title, logo_element]], colWidths=[available_width - 17 * mm, 17 * mm], hAlign="LEFT")
    header.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
    story: list[Any] = [header, Paragraph(f"{html.escape(period_label)} | Emitido em {date.today():%d/%m/%Y} | Registros: {len(frame)}", body_style)]
    total_column = next((column for column in ("Saldo remanescente", "Valor", "Total acordado", "Valor da parcela", "Valor vencido (R$)") if column in frame.columns), None)
    if total_column and not frame.empty:
        total = float(pd.to_numeric(frame[total_column], errors="coerce").fillna(0).sum())
        total_text = "R$ " + f"{total:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        story.append(Paragraph(f"Total de {html.escape(total_column)}: <b>{total_text}</b>", body_style))
    story.append(Spacer(1, 3 * mm))
    if frame.empty:
        story.append(Paragraph("Nenhum registro encontrado para os filtros selecionados.", body_style))
    else:
        headers = [Paragraph(html.escape(str(column)), header_style) for column in frame.columns]
        table_data: list[list[Any]] = [headers]
        money_words = ("Valor", "Principal", "Multa", "Juros", "Desconto", "Total", "Entrada", "Saldo")
        for record in frame.itertuples(index=False, name=None):
            cells = []
            for column, value in zip(frame.columns, record):
                if pd.isna(value):
                    text_value = ""
                elif any(word in str(column) for word in money_words) and isinstance(value, (int, float)):
                    text_value = "R$ " + f"{float(value):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
                elif "Data" in str(column) or "Vencimento" in str(column):
                    try:
                        text_value = date.fromisoformat(str(value)[:10]).strftime("%d/%m/%Y")
                    except ValueError:
                        text_value = str(value)
                else:
                    text_value = str(value)
                cells.append(Paragraph(html.escape(text_value).replace("\n", "<br/>"), small_style))
            table_data.append(cells)
        col_width = available_width / len(frame.columns)
        table = LongTable(table_data, colWidths=[col_width] * len(frame.columns), repeatRows=1, hAlign="LEFT")
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), brand),
            ("GRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CBD5E1")),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("LEFTPADDING", (0, 0), (-1, -1), 3), ("RIGHTPADDING", (0, 0), (-1, -1), 3),
            ("TOPPADDING", (0, 0), (-1, -1), 3), ("BOTTOMPADDING", (0, 0), (-1, -1), 3),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
        ]))
        story.append(table)

    def footer(canvas: Any, document: Any) -> None:
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
        canvas.line(13 * mm, 12 * mm, page_size[0] - 13 * mm, 12 * mm)
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(colors.HexColor("#64748B"))
        canvas.drawString(13 * mm, 7 * mm, company)
        canvas.drawRightString(page_size[0] - 13 * mm, 7 * mm, f"Página {document.page}")
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    return buffer.getvalue()


def overdue_invoices_for_customer(
    customer: str,
    db_path: Path | str = DB_PATH,
    as_of: date | None = None,
) -> pd.DataFrame:
    as_of = as_of or date.today()
    frame = invoices_frame(db_path)
    if frame.empty:
        return frame
    return frame[
        (frame["customer"] == customer)
        & (frame["status"] == "Aberto")
        & (frame["due_date"] < as_of.isoformat())
    ].copy()


def parse_customer_emails(raw: str) -> list[str]:
    addresses = [address.strip() for address in raw.split(";") if address.strip()]
    for address in addresses:
        local, separator, domain = address.partition("@")
        if (
            not separator
            or not local
            or not domain
            or "@" in domain
            or any(character.isspace() for character in address)
            or "." not in domain
        ):
            raise ValueError("Informe e-mails válidos separados por ponto e vírgula.")
    return addresses


def negotiation_candidates(
    db_path: Path | str = DB_PATH,
    as_of: date | None = None,
    threshold_days: int | None = None,
) -> pd.DataFrame:
    """Return overdue open invoices for customers over the configured negotiation threshold."""
    as_of = as_of or date.today()
    threshold_days = int(get_setting("negotiation_threshold_days", db_path) if threshold_days is None else threshold_days)
    frame = invoices_frame(db_path)
    if frame.empty:
        return frame
    overdue = frame[(frame["status"] == "Aberto") & (frame["due_date"] < as_of.isoformat())].copy()
    if overdue.empty:
        return overdue
    eligible = set(
        overdue.groupby("customer")["dias_atraso"].max().loc[lambda days: days > threshold_days].index
    )
    return overdue[overdue["customer"].isin(eligible)].copy()


def calculate_client_negotiation(
    invoices: pd.DataFrame,
    as_of: date,
    discount_percent: float = 0,
    fine_percent: float = DEFAULT_FINE_PERCENT,
    interest_percent: float = DEFAULT_INTEREST_DAILY_PERCENT,
) -> dict[str, Any]:
    if not 0 <= discount_percent <= 100:
        raise ValueError("O desconto deve estar entre 0% e 100%.")
    if invoices.empty:
        raise ValueError("O cliente não tem boletos vencidos em aberto para negociar.")
    details = []
    for row in invoices.itertuples():
        calculation = calculate_negotiation(
            float(row.amount), date.fromisoformat(row.due_date), as_of, 0, fine_percent, interest_percent
        )
        details.append({
            "invoice_number": str(row.invoice_number),
            "principal": calculation["principal"],
            "days_overdue": calculation["days_overdue"],
            "fine": calculation["fine"],
            "interest": calculation["interest"],
        })
    principal = _money_round(sum(item["principal"] for item in details))
    fine = _money_round(sum(item["fine"] for item in details))
    interest = _money_round(sum(item["interest"] for item in details))
    updated_total = _money_round(principal + fine + interest)
    discountable_total = _money_round(fine + interest)
    discount = _money_round(discountable_total * discount_percent / 100)
    return {
        "principal": principal,
        "fine": fine,
        "interest": interest,
        "discountable_total": discountable_total,
        "discount": discount,
        "total": round(updated_total - discount, 2),
        "invoice_count": len(details),
        "fine_percent": fine_percent,
        "interest_percent": interest_percent,
        "max_days_overdue": max(item["days_overdue"] for item in details),
        "invoice_details": details,
    }


def update_customer_email(customer: str, email: str, db_path: Path | str = DB_PATH) -> None:
    customer, email = customer.strip(), email.strip()
    if not customer:
        raise ValueError("Informe o cliente.")
    if email:
        parse_customer_emails(email)
    now = datetime.now().isoformat(timespec="seconds")
    with connect(db_path) as db:
        db.execute(
            "INSERT INTO customers(customer, email, updated_at) VALUES (?, ?, ?) "
            "ON CONFLICT(customer) DO UPDATE SET email=excluded.email, updated_at=excluded.updated_at",
            (customer, email, now),
        )
        _log(db, None, "E-mail de cliente atualizado", f"{customer}: {email or '(removido)'}.", date.today())


def contact_due(invoice_number: str, db_path: Path | str = DB_PATH, today: date | None = None) -> bool:
    today = today or date.today()
    with connect(db_path) as db:
        row = db.execute("SELECT * FROM invoices WHERE invoice_number=?", (invoice_number,)).fetchone()
        if not row or row["status"] != "Aberto" or row["email_count"] >= 4:
            return False
        if row["collection_deferred_until"] and row["collection_deferred_until"] >= today.isoformat():
            return False
        if row["last_contact"] == today.isoformat():
            return False
        intervals = list(get_setting("email_intervals", db_path))
        default_intervals = DEFAULT_SETTINGS["email_intervals"]
        while len(intervals) < 4:
            intervals.append(default_intervals[len(intervals)])
        stage_index = row["email_count"]
        threshold = intervals[stage_index]
        if stage_index == 3:
            threshold = max(threshold, 5)
        due = date.fromisoformat(row["due_date"])
        if (today - due).days < threshold:
            return False
        if row["last_contact"]:
            minimum_gap = intervals[stage_index] - intervals[stage_index - 1]
            if (today - date.fromisoformat(row["last_contact"])).days < minimum_gap:
                return False
    return True


def defer_collection(
    invoice_number: str,
    until: date,
    db_path: Path | str = DB_PATH,
    when: date | None = None,
) -> None:
    """Pause collection through the chosen date without changing invoice due date."""
    when = when or date.today()
    if until <= when:
        raise ValueError("A data da prorrogação deve ser posterior a hoje.")
    with connect(db_path) as db:
        row = db.execute(
            "SELECT due_date, status FROM invoices WHERE invoice_number=?",
            (invoice_number,),
        ).fetchone()
        if not row or row["status"] != "Aberto":
            raise ValueError("Apenas duplicatas em aberto podem ter a cobrança prorrogada.")
        db.execute(
            "UPDATE invoices SET collection_deferred_until=?, updated_at=? WHERE invoice_number=?",
            (until.isoformat(), datetime.now().isoformat(timespec="seconds"), invoice_number),
        )
        _log(
            db, invoice_number, "Cobrança prorrogada",
            f"Cobrança suspensa até {until.strftime('%d/%m/%Y')}; vencimento original mantido em {date.fromisoformat(row['due_date']).strftime('%d/%m/%Y')}.",
            when,
        )


def create_email(
    invoice_number: str,
    stage: int,
    db_path: Path | str = DB_PATH,
    template_id: int | None = None,
) -> EmailMessage:
    if stage not in (1, 2, 3, 4):
        raise ValueError("A sequência de cobrança aceita até quatro e-mails.")
    template_id = stage if template_id is None else int(template_id)
    if template_id not in (1, 2, 3, 4, 5):
        raise ValueError("Selecione um dos cinco modelos de e-mail.")
    with connect(db_path) as db:
        row = db.execute(
            "SELECT i.*, COALESCE(c.email, '') email, COALESCE(m.source_invoice_number, i.invoice_number) AS source_invoice_number "
            "FROM invoices i LEFT JOIN customers c ON c.customer=i.customer "
            "LEFT JOIN invoice_identity_map m ON m.invoice_key=i.invoice_number WHERE i.invoice_number=?",
            (invoice_number,),
        ).fetchone()
    if not row:
        raise ValueError("Duplicata não encontrada.")
    recipients = parse_customer_emails(row["email"])
    if not recipients:
        raise ValueError("Cadastre ao menos um e-mail do cliente antes de gerar a mensagem.")
    template = get_setting("templates", db_path)[str(template_id)]
    company = get_setting("company_name", db_path)
    company_cnpj = get_setting("company_cnpj", db_path)
    company_phone = get_setting("company_phone", db_path)
    company_address = get_setting("company_address", db_path)
    company_email = get_setting("company_email", db_path)
    context = {
        "empresa": company,
        "cliente": row["customer"],
        "duplicata": row["source_invoice_number"],
        "valor": f"R$ {row['amount']:,.2f}".replace(",", "X").replace(".", ",").replace("X", "."),
        "vencimento": date.fromisoformat(row["due_date"]).strftime("%d/%m/%Y"),
        "cnpj": company_cnpj,
        "telefone": company_phone,
        "endereco": company_address,
        "email_empresa": company_email,
    }
    body = template["body"].format(**context)
    signature_text = get_setting("email_signature_text", db_path).strip()
    company_details = [
        f"CNPJ: {company_cnpj}" if company_cnpj else "",
        f"Telefone: {company_phone}" if company_phone else "",
        company_address,
        f"E-mail: {company_email}" if company_email else "",
    ]
    extra_signature = [line for line in [signature_text, *company_details] if line]
    if extra_signature:
        body = f"{body.rstrip()}\n\n" + "\n".join(extra_signature)

    msg = EmailMessage()
    msg["To"] = ", ".join(recipients)
    msg["Subject"] = template["subject"].format(**context)
    msg.set_content(body)
    html_body = "<html><body>" + html.escape(body).replace("\n", "<br>\n")
    signature_image_path = get_setting("email_signature_image", db_path)
    if signature_image_path and Path(signature_image_path).is_file():
        image_path = Path(signature_image_path)
        mime_type, _ = mimetypes.guess_type(image_path.name)
        if not mime_type or not mime_type.startswith("image/"):
            raise ValueError("O arquivo da imagem de assinatura não tem um formato de imagem reconhecido.")
        image_cid = "cobranca-signature-image"
        html_body += f'<br><img src="cid:{image_cid}" alt="Assinatura" style="max-width:360px;max-height:180px">'
    html_body += "</body></html>"
    msg.add_alternative(html_body, subtype="html")
    if signature_image_path and Path(signature_image_path).is_file():
        image_path = Path(signature_image_path)
        mime_type, _ = mimetypes.guess_type(image_path.name)
        maintype, subtype = mime_type.split("/", 1)
        msg.get_body(preferencelist=("html",)).add_related(
            image_path.read_bytes(), maintype=maintype, subtype=subtype,
            cid="cobranca-signature-image", filename=image_path.name, disposition="inline",
        )
    return msg


def create_consolidated_email(
    customer: str,
    db_path: Path | str = DB_PATH,
    recipients_override: str | None = None,
) -> EmailMessage:
    """Compose one editable-template email listing every open invoice for a customer."""
    customer = str(customer).strip()
    with connect(db_path) as db:
        rows = db.execute(
            "SELECT i.*, COALESCE(m.source_invoice_number, i.invoice_number) AS source_invoice_number, "
            "COALESCE(c.email, '') AS email FROM invoices i "
            "LEFT JOIN customers c ON c.customer=i.customer "
            "LEFT JOIN invoice_identity_map m ON m.invoice_key=i.invoice_number "
            "WHERE i.customer=? AND i.status='Aberto' "
            "AND (i.collection_deferred_until IS NULL OR i.collection_deferred_until < ?) "
            "ORDER BY i.due_date, i.invoice_number",
            (customer, date.today().isoformat()),
        ).fetchall()
    if len(rows) < 2:
        raise ValueError("O cliente precisa ter pelo menos duas duplicatas elegíveis em aberto para gerar a cobrança consolidada.")
    recipients = parse_customer_emails(rows[0]["email"] if recipients_override is None else recipients_override)
    if not recipients:
        raise ValueError("Cadastre ao menos um e-mail do cliente antes de gerar a mensagem.")

    company = str(get_setting("company_name", db_path) or "")
    company_cnpj = str(get_setting("company_cnpj", db_path) or "")
    company_phone = str(get_setting("company_phone", db_path) or "")
    company_address = str(get_setting("company_address", db_path) or "")
    company_email = str(get_setting("company_email", db_path) or "")
    today = date.today()
    lines = []
    total = 0.0
    for row in rows:
        due = date.fromisoformat(row["due_date"])
        amount = float(row["amount"])
        total += amount
        due_label = due.strftime("%d/%m/%Y")
        timing = f"atraso de {(today - due).days} dia(s)" if due < today else "vence hoje" if due == today else f"a vencer em {(due - today).days} dia(s)"
        lines.append(
            f"• Parcela {row['source_invoice_number']} — vencimento {due_label} — "
            f"{currency_label(amount)} — {timing}"
        )
    context = {
        "empresa": company,
        "cliente": customer,
        "quantidade": str(len(rows)),
        "parcelas": "\n".join(lines),
        "valor_total": currency_label(total),
        "email_empresa": company_email,
    }
    template = get_setting("templates", db_path)["consolidado"]
    try:
        body = template["body"].format(**context)
        subject = template["subject"].format(**context)
    except (KeyError, ValueError) as error:
        raise ValueError(f"O modelo de cobrança consolidada contém um campo inválido: {error}") from error
    extra_signature = [
        str(get_setting("email_signature_text", db_path) or "").strip(),
        f"CNPJ: {company_cnpj}" if company_cnpj else "",
        f"Telefone: {company_phone}" if company_phone else "",
        company_address,
        f"E-mail: {company_email}" if company_email else "",
    ]
    extra_signature = [line for line in extra_signature if line]
    if extra_signature:
        body = f"{body.rstrip()}\n\n" + "\n".join(extra_signature)

    msg = EmailMessage()
    msg["To"] = ", ".join(recipients)
    msg["Subject"] = subject
    msg.set_content(body)
    html_body = "<html><body>" + html.escape(body).replace("\n", "<br>\n")
    signature_image_path = str(get_setting("email_signature_image", db_path) or "")
    if signature_image_path and Path(signature_image_path).is_file():
        image_path = Path(signature_image_path)
        mime_type, _ = mimetypes.guess_type(image_path.name)
        if not mime_type or not mime_type.startswith("image/"):
            raise ValueError("O arquivo da imagem de assinatura não tem um formato de imagem reconhecido.")
        html_body += '<br><img src="cid:cobranca-signature-image" alt="Assinatura" style="max-width:360px;max-height:180px">'
    html_body += "</body></html>"
    msg.add_alternative(html_body, subtype="html")
    if signature_image_path and Path(signature_image_path).is_file():
        image_path = Path(signature_image_path)
        mime_type, _ = mimetypes.guess_type(image_path.name)
        maintype, subtype = mime_type.split("/", 1)
        msg.get_body(preferencelist=("html",)).add_related(
            image_path.read_bytes(), maintype=maintype, subtype=subtype,
            cid="<cobranca-signature-image>", filename=image_path.name,
        )
    return msg


def record_consolidated_contact(customer: str, db_path: Path | str = DB_PATH, when: date | None = None) -> int:
    """Record a consolidated message against each included open invoice."""
    when = when or date.today()
    now = datetime.now().isoformat(timespec="seconds")
    with connect(db_path) as db:
        rows = db.execute(
            "SELECT invoice_number, email_count, last_contact FROM invoices "
            "WHERE customer=? AND status='Aberto' "
            "AND (collection_deferred_until IS NULL OR collection_deferred_until < ?) "
            "ORDER BY due_date, invoice_number",
            (str(customer).strip(), when.isoformat()),
        ).fetchall()
        if len(rows) < 2:
            raise ValueError("O cliente precisa ter pelo menos duas duplicatas elegíveis em aberto para registrar a cobrança consolidada.")
        if any(row["last_contact"] == when.isoformat() for row in rows):
            raise ValueError("Uma ou mais duplicatas deste cliente já têm e-mail registrado hoje. Atualize a lista antes de enviar outra cobrança consolidada.")
        for row in rows:
            stage = int(row["email_count"]) + 1
            db.execute(
                "UPDATE invoices SET email_count=?, last_contact=?, updated_at=? WHERE invoice_number=?",
                (stage, when.isoformat(), now, row["invoice_number"]),
            )
            _log(
                db, row["invoice_number"], f"E-mail {stage} registrado",
                "Cobrança consolidada registrada como enviada para o cliente.", when,
            )
    return len(rows)


def customer_email(customer: str, db_path: Path | str = DB_PATH) -> str:
    with connect(db_path) as db:
        row = db.execute("SELECT email FROM customers WHERE customer=?", (customer,)).fetchone()
    return str(row["email"] or "") if row else ""


def create_document_email(
    kind: str,
    customer: str,
    recipients: str,
    context: dict[str, str],
    attachment_name: str,
    attachment_bytes: bytes,
    db_path: Path | str = DB_PATH,
) -> EmailMessage:
    """Compose a proposal or agreement email with its PDF attached."""
    if kind not in {"proposta", "termo"}:
        raise ValueError("Tipo de e-mail de documento não reconhecido.")
    addresses = parse_customer_emails(recipients)
    if not addresses:
        raise ValueError("Informe pelo menos um e-mail do cliente, separado por ponto e vírgula.")
    template = get_setting("templates", db_path)[kind]
    tokens = {
        "empresa": str(get_setting("company_name", db_path) or "Empresa"),
        "cliente": customer,
        "valor": "",
        "entrada": "",
        "parcelas": "",
        "duplicatas": "",
        "data": date.today().strftime("%d/%m/%Y"),
        **{key: str(value) for key, value in context.items()},
    }
    try:
        subject = template["subject"].format(**tokens)
        body = template["body"].format(**tokens)
    except KeyError as error:
        raise ValueError(f"O modelo de e-mail usa um campo não reconhecido: {{{error.args[0]}}}.") from error

    company_details = [
        f"CNPJ: {get_setting('company_cnpj', db_path)}" if get_setting("company_cnpj", db_path) else "",
        f"Telefone: {get_setting('company_phone', db_path)}" if get_setting("company_phone", db_path) else "",
        str(get_setting("company_address", db_path) or ""),
        f"E-mail: {get_setting('company_email', db_path)}" if get_setting("company_email", db_path) else "",
    ]
    signature_text = str(get_setting("email_signature_text", db_path) or "").strip()
    footer = [line for line in [signature_text, *company_details] if line]
    if footer:
        body = f"{body.rstrip()}\n\n" + "\n".join(footer)

    message = EmailMessage()
    message["To"] = ", ".join(addresses)
    message["Subject"] = subject
    message.set_content(body)
    html_body = "<html><body>" + html.escape(body).replace("\n", "<br>\n")
    signature_image_path = str(get_setting("email_signature_image", db_path) or "")
    if signature_image_path and Path(signature_image_path).is_file():
        image_path = Path(signature_image_path)
        mime_type, _ = mimetypes.guess_type(image_path.name)
        if not mime_type or not mime_type.startswith("image/"):
            raise ValueError("O arquivo da imagem de assinatura não tem um formato de imagem reconhecido.")
        html_body += '<br><img src="cid:cobranca-signature-image" alt="Assinatura" style="max-width:360px;max-height:180px">'
    html_body += "</body></html>"
    message.add_alternative(html_body, subtype="html")
    if signature_image_path and Path(signature_image_path).is_file():
        mime_type, _ = mimetypes.guess_type(signature_image_path)
        maintype, subtype = mime_type.split("/", 1)
        message.get_body(preferencelist=("html",)).add_related(
            Path(signature_image_path).read_bytes(), maintype=maintype, subtype=subtype,
            cid="cobranca-signature-image", filename=Path(signature_image_path).name, disposition="inline",
        )
    message.add_attachment(
        attachment_bytes, maintype="application", subtype="pdf",
        filename=Path(attachment_name).name,
    )
    return message


def _find_executable(name: str) -> str | None:
    executable = shutil.which(name)
    if executable:
        return executable
    if sys.platform != "win32":
        return None
    try:
        import winreg

        for hive in (winreg.HKEY_CURRENT_USER, winreg.HKEY_LOCAL_MACHINE):
            for key_path in (rf"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{name}.exe", rf"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\{name}.exe"):
                try:
                    with winreg.OpenKey(hive, key_path) as key:
                        path, _ = winreg.QueryValueEx(key, None)
                        if Path(path).is_file():
                            return path
                except OSError:
                    pass
    except ImportError:
        pass
    return None


def open_thunderbird_draft(message: EmailMessage) -> None:
    executable = _find_executable("thunderbird")
    if not executable:
        raise RuntimeError("Thunderbird não foi encontrado. Instale-o ou use o arquivo .eml.")

    def quote(value: str) -> str:
        return "'" + value.replace("\\", "\\\\").replace("'", "\\'").replace("\r", " ").replace("\n", "\\n") + "'"

    to = message.get("To", "")
    subject = message.get("Subject", "")
    attachment_paths = []
    attachment_parts = [
        part for part in message.walk()
        if part.get_content_disposition() == "attachment" and part.get_filename()
    ]
    if attachment_parts:
        attachment_dir = Path(tempfile.mkdtemp(prefix="cobranca_email_"))
        for part in attachment_parts:
            attachment_path = attachment_dir / Path(part.get_filename()).name
            attachment_path.write_bytes(part.get_payload(decode=True) or b"")
            attachment_paths.append(attachment_path.as_uri())
    html_part = message.get_body(preferencelist=("html",))
    plain_part = message.get_body(preferencelist=("plain",))
    body = plain_part.get_content() if plain_part else ""
    if html_part:
        body = html_part.get_content()
        image_part = next((part for part in message.walk() if part.get_content_maintype() == "image" and part.get_content_disposition() == "inline"), None)
        if image_part:
            content_id = (image_part.get("Content-ID", "").strip("<>") or "cobranca-signature-image")
            mime_type = image_part.get_content_type()
            image_data = base64.b64encode(image_part.get_content()).decode("ascii")
            data_uri = f"data:{mime_type};base64,{image_data}"
            body = body.replace(f"cid:{content_id}", data_uri)
    compose_fields = [f"to={quote(to)}", f"subject={quote(subject)}", f"body={quote(body)}"]
    if html_part:
        compose_fields.append("format='html'")
    if attachment_paths:
        compose_fields.append(f"attachment={quote(','.join(attachment_paths))}")
    compose = ",".join(compose_fields)
    if len(compose) > 24000:
        raise RuntimeError("O conteúdo da assinatura é grande demais para abrir diretamente no Thunderbird. Baixe o .eml para preservar a imagem.")
    subprocess.Popen([executable, "-compose", compose], close_fds=True)


def open_outlook_draft(message: EmailMessage) -> None:
    if sys.platform != "win32":
        raise RuntimeError("A abertura direta no Outlook está disponível nesta versão para Windows.")
    if not shutil.which("powershell.exe"):
        raise RuntimeError("O PowerShell do Windows não foi encontrado.")
    html_part = message.get_body(preferencelist=("html",))
    image_part = next((part for part in message.walk() if part.get_content_maintype() == "image" and part.get_content_disposition() == "inline"), None)
    temp_paths: list[str] = []
    try:
        image_path = ""
        image_cid = ""
        if image_part:
            suffix = mimetypes.guess_extension(image_part.get_content_type()) or ".img"
            with tempfile.NamedTemporaryFile(prefix="cobranca_assinatura_", suffix=suffix, delete=False) as temp_image:
                temp_image.write(image_part.get_content())
            image_path = temp_image.name
            temp_paths.append(image_path)
            image_cid = image_part.get("Content-ID", "").strip("<>")
        attachment_paths = []
        for part in message.walk():
            if part.get_content_disposition() != "attachment" or not part.get_filename():
                continue
            suffix = Path(part.get_filename()).suffix or ".bin"
            with tempfile.NamedTemporaryFile(prefix="cobranca_anexo_", suffix=suffix, delete=False) as temp_attachment:
                temp_attachment.write(part.get_payload(decode=True) or b"")
            attachment_paths.append(temp_attachment.name)
            temp_paths.append(temp_attachment.name)
        data = json.dumps(
            {
                "to": message.get("To", ""),
                "subject": message.get("Subject", ""),
                "body": message.get_body(preferencelist=("plain",)).get_content(),
                "html": html_part.get_content() if html_part else "",
                "image_path": image_path,
                "image_cid": image_cid,
                "attachments": attachment_paths,
            },
            ensure_ascii=False,
        ).encode("utf-8")
        encoded_data = base64.b64encode(data).decode("ascii")
        script = (
            f"$data=[Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{encoded_data}')) | ConvertFrom-Json; "
            "$outlook=New-Object -ComObject Outlook.Application; "
            "$mail=$outlook.CreateItem(0); $mail.To=$data.to.Replace(',', ';'); $mail.Subject=$data.subject; "
            "if ($data.html) { $mail.HTMLBody=$data.html } else { $mail.Body=$data.body }; "
            "if ($data.image_path) { $attachment=$mail.Attachments.Add($data.image_path); "
            "$attachment.PropertyAccessor.SetProperty('http://schemas.microsoft.com/mapi/proptag/0x3712001F', $data.image_cid) }; "
            "foreach ($path in $data.attachments) { $mail.Attachments.Add($path) | Out-Null }; "
            "$mail.Display()"
        )
        encoded_script = base64.b64encode(script.encode("utf-16le")).decode("ascii")
        result = subprocess.run(["powershell.exe", "-NoProfile", "-EncodedCommand", encoded_script], capture_output=True, text=True, timeout=30)
        if result.returncode:
            detail = (result.stderr or result.stdout).strip()
            raise RuntimeError(detail or "Não foi possível abrir um rascunho no Outlook.")
    finally:
        for temp_path in temp_paths:
            Path(temp_path).unlink(missing_ok=True)


def record_contact(
    invoice_number: str,
    stage: int,
    db_path: Path | str = DB_PATH,
    when: date | None = None,
    template_id: int | None = None,
) -> None:
    when = when or date.today()
    template_id = stage if template_id is None else int(template_id)
    if template_id not in (1, 2, 3, 4, 5):
        raise ValueError("Selecione um dos cinco modelos de e-mail.")
    template_name = get_setting("templates", db_path)[str(template_id)]["name"] if template_id != stage else ""
    with connect(db_path) as db:
        row = db.execute("SELECT email_count, status, last_contact, collection_deferred_until FROM invoices WHERE invoice_number=?", (invoice_number,)).fetchone()
        if not row or row["status"] != "Aberto":
            raise ValueError("A duplicata não está em aberto.")
        if row["collection_deferred_until"] and row["collection_deferred_until"] >= when.isoformat():
            raise ValueError(f"A cobrança desta duplicata está prorrogada até {date.fromisoformat(row['collection_deferred_until']).strftime('%d/%m/%Y')}.")
        if stage != row["email_count"] + 1 or stage > 4:
            raise ValueError("Registre os e-mails na ordem, até o quarto.")
        if row["last_contact"] == when.isoformat():
            raise ValueError("Já há um e-mail registrado para esta duplicata hoje.")
        db.execute("UPDATE invoices SET email_count=?, last_contact=?, updated_at=? WHERE invoice_number=?", (stage, when.isoformat(), datetime.now().isoformat(timespec="seconds"), invoice_number))
        detail = "Mensagem gerada e marcada como enviada pela equipe."
        if template_id != stage:
            detail += f" Modelo utilizado: {template_id} ({template_name})."
        _log(db, invoice_number, f"E-mail {stage} registrado", detail, when)


def mark_contact_unsent(
    invoice_number: str,
    reason: str,
    db_path: Path | str = DB_PATH,
    when: date | None = None,
) -> None:
    """Undo today's latest email registration and log that delivery failed."""
    when = when or date.today()
    reason = str(reason).strip()
    if not reason:
        raise ValueError("Informe o motivo pelo qual o e-mail não foi enviado.")
    with connect(db_path) as db:
        row = db.execute(
            "SELECT email_count, status, last_contact FROM invoices WHERE invoice_number=?",
            (invoice_number,),
        ).fetchone()
        if not row or row["status"] != "Aberto":
            raise ValueError("A duplicata não está em aberto.")
        stage = int(row["email_count"])
        if stage < 1 or row["last_contact"] != when.isoformat():
            raise ValueError("Só é possível reverter um e-mail registrado hoje.")
        event = db.execute(
            "SELECT id FROM history WHERE invoice_number=? AND event_type=? ORDER BY id DESC LIMIT 1",
            (invoice_number, f"E-mail {stage} registrado"),
        ).fetchone()
        if not event:
            raise ValueError("Não foi encontrado no histórico o registro de envio de hoje.")
        previous_contact = None
        if stage > 1:
            previous_event = db.execute(
                "SELECT event_date FROM history WHERE invoice_number=? AND event_type=? AND id<? ORDER BY id DESC LIMIT 1",
                (invoice_number, f"E-mail {stage - 1} registrado", event["id"]),
            ).fetchone()
            if previous_event:
                previous_contact = previous_event["event_date"]
        db.execute(
            "UPDATE invoices SET email_count=?, last_contact=?, updated_at=? WHERE invoice_number=?",
            (stage - 1, previous_contact, datetime.now().isoformat(timespec="seconds"), invoice_number),
        )
        db.execute(
            "UPDATE history SET event_type=?, details=? WHERE id=?",
            (f"E-mail {stage} não enviado", f"Envio desfeito. Motivo: {reason}", event["id"]),
        )


def _last_day_without_charges(due_date: date) -> date:
    """Vencimento no sábado ou domingo pode ser pago na segunda-feira (feriados não são considerados)."""
    return due_date + timedelta(days=7 - due_date.weekday()) if due_date.weekday() >= 5 else due_date


def calculate_negotiation(
    principal: float,
    due_date: date,
    as_of: date,
    discount: float = 0,
    fine_percent: float = DEFAULT_FINE_PERCENT,
    interest_percent: float = DEFAULT_INTEREST_DAILY_PERCENT,
) -> dict[str, float | int]:
    if not 0 <= fine_percent <= 100 or not 0 <= interest_percent <= 100:
        raise ValueError("As taxas de multa e juros devem estar entre 0% e 100%.")
    if not 0 <= discount <= 100:
        raise ValueError("O desconto deve estar entre 0% e 100%.")
    days = max((as_of - due_date).days, 0)
    principal = _money_round(principal)
    # Passado o prazo, os juros contam desde o vencimento original, não desde a segunda-feira.
    charged_days = days if as_of > _last_day_without_charges(due_date) else 0
    base = Decimal(str(principal)) / 100
    fine = _money_round(base * Decimal(str(fine_percent))) if charged_days > 0 else 0.0
    interest = _money_round(base * Decimal(str(interest_percent)) * charged_days)
    updated = _money_round(principal + fine + interest)
    discountable_total = _money_round(fine + interest)
    discount_amount = _money_round(discountable_total * discount / 100)
    return {"days_overdue": days, "principal": principal, "fine": fine, "interest": interest, "discountable_total": discountable_total, "discount": discount_amount, "total": _money_round(updated - discount_amount)}


def save_negotiation(
    invoice_number: str,
    discount_percent: float,
    installments: int,
    first_due: date,
    notes: str = "",
    db_path: Path | str = DB_PATH,
    as_of: date | None = None,
) -> tuple[int, dict[str, float | int]]:
    as_of = as_of or date.today()
    if not 0 <= discount_percent <= 100 or installments < 1 or installments > 60:
        raise ValueError("Desconto deve estar entre 0% e 100%; parcelas entre 1 e 60.")
    rates = charge_rates(db_path)
    with connect(db_path) as db:
        invoice = db.execute("SELECT * FROM invoices WHERE invoice_number=?", (invoice_number,)).fetchone()
        if not invoice or invoice["status"] != "Aberto":
            raise ValueError("A duplicata precisa estar em aberto para negociação.")
        result = calculate_negotiation(invoice["amount"], date.fromisoformat(invoice["due_date"]), as_of, discount_percent, **rates)
        cur = db.execute(
            "INSERT INTO negotiations(invoice_number, client, created_at, principal, days_overdue, fine, interest, discount, total, installments, notes, fine_percent, interest_percent, agreement_status) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Ativo')",
            (invoice_number, invoice["customer"], datetime.now().isoformat(timespec="seconds"), result["principal"], result["days_overdue"], result["fine"], result["interest"], result["discount"], result["total"], installments, notes, rates["fine_percent"], rates["interest_percent"]),
        )
        negotiation_id = cur.lastrowid
        db.execute(
            "INSERT INTO negotiation_invoices(negotiation_id, invoice_number, principal, days_overdue, fine, interest) VALUES (?, ?, ?, ?, ?, ?)",
            (negotiation_id, invoice_number, result["principal"], result["days_overdue"], result["fine"], result["interest"]),
        )
        db.execute("UPDATE invoices SET status='Negociado' WHERE invoice_number=?", (invoice_number,))
        cents = round(float(result["total"]) * 100)
        base, remainder = divmod(cents, installments)
        for number in range(1, installments + 1):
            installment_amount = (base + (1 if number <= remainder else 0)) / 100
            due = first_due + timedelta(days=30 * (number - 1))
            db.execute(
                "INSERT INTO installments(negotiation_id, installment_number, amount, due_date) VALUES (?, ?, ?, ?)",
                (negotiation_id, number, installment_amount, due.isoformat()),
            )
        _log(db, invoice_number, "Negociação registrada", f"Total {currency_label(result['total'])} em {installments} parcela(s). {notes}".strip(), as_of)
    return int(negotiation_id), result


def save_client_negotiation(
    customer: str,
    discount_percent: float,
    installment_due_dates: list[date],
    notes: str = "",
    entry_amount: float = 0,
    entry_due_date: date | None = None,
    db_path: Path | str = DB_PATH,
    as_of: date | None = None,
    contact_name: str = "",
    contact_phone: str = "",
    contact_email: str = "",
) -> tuple[int, dict[str, Any]]:
    as_of = as_of or date.today()
    if not 0 <= discount_percent <= 100:
        raise ValueError("O desconto deve estar entre 0% e 100%.")
    if len(installment_due_dates) > 60:
        raise ValueError("Informe no máximo 60 parcelas além da entrada.")
    invoices = overdue_invoices_for_customer(customer, db_path, as_of)
    threshold_days = int(get_setting("negotiation_threshold_days", db_path))
    if invoices.empty or int(invoices["dias_atraso"].max()) <= threshold_days:
        raise ValueError(f"O cliente precisa ter pelo menos um boleto com mais de {threshold_days} dias de atraso.")
    if invoices["status"].ne("Aberto").any():
        raise ValueError("Todos os boletos em aberto do cliente precisam estar disponíveis para negociação.")
    calculation = calculate_client_negotiation(invoices, as_of, discount_percent, **charge_rates(db_path))
    entry_amount = _money_round(float(entry_amount))
    if entry_amount < 0 or entry_amount > calculation["total"]:
        raise ValueError("A entrada deve estar entre R$ 0,00 e o total negociado.")
    if entry_amount > 0 and not isinstance(entry_due_date, date):
        raise ValueError("Informe o vencimento da entrada.")
    if isinstance(entry_due_date, datetime):
        entry_due_date = entry_due_date.date()
    if entry_amount == 0:
        entry_due_date = None
    if not installment_due_dates and entry_amount < calculation["total"]:
        raise ValueError("Informe pelo menos uma parcela para o saldo após a entrada.")
    if installment_due_dates and entry_amount >= calculation["total"]:
        raise ValueError("Quando a entrada quitar todo o acordo, não informe parcelas adicionais.")
    for due in installment_due_dates:
        if isinstance(due, datetime):
            continue
        if not isinstance(due, date):
            raise ValueError("Informe uma data de vencimento válida para cada parcela.")

    now = datetime.now().isoformat(timespec="seconds")
    calculation["entry"] = entry_amount
    calculation["entry_due_date"] = entry_due_date.isoformat() if entry_due_date else ""
    calculation["installment_balance"] = _money_round(calculation["total"] - entry_amount)
    with connect(db_path) as db:
        invoice_numbers = [item["invoice_number"] for item in calculation["invoice_details"]]
        placeholder = ",".join("?" for _ in invoice_numbers)
        rows_now = db.execute(
            f"SELECT invoice_number, status FROM invoices WHERE invoice_number IN ({placeholder})",
            invoice_numbers,
        ).fetchall()
        if len(rows_now) != len(invoice_numbers) or any(row["status"] != "Aberto" for row in rows_now):
            raise ValueError("A lista de boletos do cliente mudou. Atualize a tela e tente novamente.")
        cur = db.execute(
            "INSERT INTO negotiations(invoice_number, client, created_at, principal, days_overdue, fine, interest, discount, total, installments, entry_amount, entry_due_date, contact_name, contact_phone, contact_email, notes, fine_percent, interest_percent, agreement_status) "
            "VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'Ativo')",
            (invoice_numbers[0], customer, now, calculation["principal"], calculation["max_days_overdue"], calculation["fine"], calculation["interest"], calculation["discount"], calculation["total"], len(installment_due_dates), entry_amount, entry_due_date.isoformat() if entry_due_date else None, contact_name.strip(), contact_phone.strip(), contact_email.strip(), notes, calculation["fine_percent"], calculation["interest_percent"]),
        )
        negotiation_id = int(cur.lastrowid)
        for item in calculation["invoice_details"]:
            invoice_number = item["invoice_number"]
            db.execute(
                "INSERT INTO negotiation_invoices(negotiation_id, invoice_number, principal, days_overdue, fine, interest) VALUES (?, ?, ?, ?, ?, ?)",
                (negotiation_id, invoice_number, item["principal"], item["days_overdue"], item["fine"], item["interest"]),
            )
            db.execute("UPDATE invoices SET status='Negociado' WHERE invoice_number=?", (invoice_number,))
            _log(db, invoice_number, "Acordo registrado", f"Incluída no acordo #{negotiation_id} com {customer}.", as_of)
        if entry_amount > 0 and entry_due_date:
            db.execute(
                "INSERT INTO installments(negotiation_id, installment_number, amount, due_date, kind) VALUES (?, 0, ?, ?, 'Entrada')",
                (negotiation_id, entry_amount, entry_due_date.isoformat()),
            )
        if installment_due_dates:
            cents = round(float(calculation["installment_balance"]) * 100)
            base, remainder = divmod(cents, len(installment_due_dates))
        else:
            base, remainder = 0, 0
        for number, due in enumerate(installment_due_dates, start=1):
            installment_amount = (base + (1 if number <= remainder else 0)) / 100
            due_date = due.date() if isinstance(due, datetime) else due
            db.execute(
                "INSERT INTO installments(negotiation_id, installment_number, amount, due_date) VALUES (?, ?, ?, ?)",
                (negotiation_id, number, installment_amount, due_date.isoformat()),
            )
        _log(db, None, "Acordo criado", f"Acordo #{negotiation_id} para {customer}: total {currency_label(calculation['total'])}; entrada {currency_label(entry_amount)}; saldo parcelado {currency_label(calculation['installment_balance'])} em {len(installment_due_dates)} parcela(s). {notes}".strip(), as_of)
    return negotiation_id, calculation


def history_frame(db_path: Path | str = DB_PATH) -> pd.DataFrame:
    with connect(db_path) as db:
        return pd.read_sql_query("SELECT * FROM history ORDER BY event_date DESC, id DESC", db)


def negotiations_frame(db_path: Path | str = DB_PATH) -> pd.DataFrame:
    with connect(db_path) as db:
        return pd.read_sql_query(
            "SELECT n.*, CASE WHEN n.client='' THEN i.customer ELSE n.client END AS customer_name "
            "FROM negotiations n LEFT JOIN invoices i ON i.invoice_number=n.invoice_number ORDER BY n.id DESC",
            db,
        )


def negotiation_invoices_frame(negotiation_id: int, db_path: Path | str = DB_PATH) -> pd.DataFrame:
    with connect(db_path) as db:
        return pd.read_sql_query(
            "SELECT COALESCE(m.source_invoice_number, ni.invoice_number) AS invoice_number, i.customer, i.due_date, ni.principal, ni.days_overdue, ni.fine, ni.interest "
            "FROM negotiation_invoices ni JOIN invoices i ON i.invoice_number=ni.invoice_number "
            "LEFT JOIN invoice_identity_map m ON m.invoice_key=ni.invoice_number "
            "WHERE ni.negotiation_id=? ORDER BY i.due_date, ni.invoice_number",
            db,
            params=(negotiation_id,),
        )


def agreement_pdf_path(negotiation_id: int, db_path: Path | str = DB_PATH) -> Path:
    with connect(db_path) as db:
        row = db.execute("SELECT pdf_path FROM negotiations WHERE id=?", (negotiation_id,)).fetchone()
    if not row:
        raise ValueError("Acordo não encontrado.")
    if row["pdf_path"]:
        saved_path = Path(row["pdf_path"])
        if saved_path.is_file():
            return saved_path
    output_dir = Path(get_setting("backup_dir", db_path)) / "acordos"
    return output_dir / f"termo_acordo_{negotiation_id:05d}.pdf"


def generate_agreement_pdf(negotiation_id: int, db_path: Path | str = DB_PATH) -> Path:
    try:
        import reportlab
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_CENTER, TA_LEFT
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
        from reportlab.lib.units import mm
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        from reportlab.platypus import (
            Image as PDFImage, LongTable, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle,
        )
    except ImportError as error:
        raise RuntimeError("A biblioteca reportlab é necessária para gerar o termo PDF. Instale as dependências do requirements.txt.") from error

    with connect(db_path) as db:
        agreement = db.execute(
            "SELECT n.*, COALESCE(NULLIF(n.client, ''), i.customer) AS customer_name "
            "FROM negotiations n LEFT JOIN invoices i ON i.invoice_number=n.invoice_number WHERE n.id=?",
            (negotiation_id,),
        ).fetchone()
        invoice_rows = db.execute(
            "SELECT COALESCE(m.source_invoice_number, ni.invoice_number) AS invoice_number, i.due_date, ni.principal, ni.days_overdue, ni.fine, ni.interest "
            "FROM negotiation_invoices ni JOIN invoices i ON i.invoice_number=ni.invoice_number "
            "LEFT JOIN invoice_identity_map m ON m.invoice_key=ni.invoice_number "
            "WHERE ni.negotiation_id=? ORDER BY i.due_date, ni.invoice_number",
            (negotiation_id,),
        ).fetchall()
        payment_rows = db.execute(
            "SELECT kind, installment_number, amount, due_date FROM installments "
            "WHERE negotiation_id=? ORDER BY CASE WHEN kind='Entrada' THEN 0 ELSE 1 END, installment_number",
            (negotiation_id,),
        ).fetchall()
    if not agreement:
        raise ValueError("Acordo não encontrado.")

    output_path = agreement_pdf_path(negotiation_id, db_path)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    company = str(get_setting("company_name", db_path) or "Empresa credora")
    company_legal_name = str(get_setting("company_legal_name", db_path) or "")
    company_cnpj = str(get_setting("company_cnpj", db_path) or "")
    company_phone = str(get_setting("company_phone", db_path) or "")
    company_email = str(get_setting("company_email", db_path) or "")
    company_address = str(get_setting("company_address", db_path) or "")
    logo_setting = str(get_setting("logo_path", db_path) or "")
    logo_file = Path(logo_setting) if logo_setting else None
    brand_color_raw = str(get_setting("brand_color", db_path) or "#2563EB")
    brand_color = colors.HexColor(brand_color_raw) if re.fullmatch(r"#[0-9A-Fa-f]{6}", brand_color_raw) else colors.HexColor("#2563EB")

    normal_font, bold_font = "Helvetica", "Helvetica-Bold"
    vera_font = Path(reportlab.__file__).resolve().parent / "fonts" / "Vera.ttf"
    vera_bold_font = Path(reportlab.__file__).resolve().parent / "fonts" / "VeraBd.ttf"
    if vera_font.is_file() and vera_bold_font.is_file():
        try:
            pdfmetrics.registerFont(TTFont("CobrancaVera", str(vera_font)))
            pdfmetrics.registerFont(TTFont("CobrancaVeraBold", str(vera_bold_font)))
        except (KeyError, OSError):
            pass
        else:
            normal_font, bold_font = "CobrancaVera", "CobrancaVeraBold"

    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "AgreementTitle", parent=styles["Title"], fontName=bold_font, fontSize=17,
        leading=21, alignment=TA_LEFT, textColor=brand_color, spaceAfter=5 * mm,
    )
    section_style = ParagraphStyle(
        "AgreementSection", parent=styles["Heading2"], fontName=bold_font,
        fontSize=11, leading=14, textColor=brand_color, spaceBefore=4 * mm, spaceAfter=2 * mm,
    )
    body_style = ParagraphStyle(
        "AgreementBody", parent=styles["BodyText"], fontName=normal_font,
        fontSize=9, leading=13, spaceAfter=2 * mm,
    )
    small_style = ParagraphStyle(
        "AgreementSmall", parent=body_style, fontSize=8, leading=10, spaceAfter=0,
    )
    header_style = ParagraphStyle(
        "AgreementHeaderCell", parent=small_style, fontName=bold_font, textColor=colors.white,
    )

    def money(value: float) -> str:
        return "R$ " + f"{float(value):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    def date_br(raw: Any) -> str:
        if not raw:
            return "-"
        try:
            parsed = date.fromisoformat(str(raw)[:10])
            return parsed.strftime("%d/%m/%Y")
        except ValueError:
            return str(raw)

    def para(text: Any, style: ParagraphStyle = body_style) -> Paragraph:
        return Paragraph(html_escape(str(text)).replace("\n", "<br/>"), style)

    created_at = datetime.fromisoformat(agreement["created_at"])
    title = para("TERMO DE FORMALIZAÇÃO DE ACORDO DE PAGAMENTO", title_style)
    logo_element: Any = ""
    if logo_file and logo_file.is_file():
        try:
            logo_element = PDFImage(str(logo_file), width=17 * mm, height=17 * mm, kind="proportional", hAlign="RIGHT")
        except (OSError, ValueError):
            logo_element = ""
    header = Table([[title, logo_element]], colWidths=[148 * mm, 18 * mm], hAlign="LEFT")
    header.setStyle(TableStyle([("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 0), ("RIGHTPADDING", (0, 0), (-1, -1), 0), ("TOPPADDING", (0, 0), (-1, -1), 0), ("BOTTOMPADDING", (0, 0), (-1, -1), 0)]))
    story: list[Any] = [
        header,
        para(f"Emitido em {created_at:%d/%m/%Y}", body_style),
        Spacer(1, 2 * mm),
        para("PARTES", section_style),
    ]
    creditor_lines = [f"<b>Credora:</b> {html_escape(company_legal_name or company)}"]
    if company_cnpj:
        creditor_lines.append(f"<b>CNPJ:</b> {html_escape(company_cnpj)}")
    if company_address:
        creditor_lines.append(f"<b>Endereço:</b> {html_escape(company_address)}")
    if company_phone:
        creditor_lines.append(f"<b>Telefone:</b> {html_escape(company_phone)}")
    if company_email:
        creditor_lines.append(f"<b>E-mail:</b> {html_escape(company_email)}")
    story.append(Paragraph("<br/>".join(creditor_lines), body_style))
    story.append(Paragraph(f"<b>Cliente:</b> {html_escape(str(agreement['customer_name']))}", body_style))
    contact_lines = []
    if agreement["contact_name"]:
        contact_lines.append(f"<b>Responsável pela negociação:</b> {html_escape(str(agreement['contact_name']))}")
    if agreement["contact_phone"]:
        contact_lines.append(f"<b>Telefone do contato:</b> {html_escape(str(agreement['contact_phone']))}")
    if agreement["contact_email"]:
        contact_lines.append(f"<b>E-mail do contato:</b> {html_escape(str(agreement['contact_email']))}")
    if contact_lines:
        story.append(Paragraph("<br/>".join(contact_lines), body_style))

    story.append(para("BOLETOS INCLUÍDOS NO ACORDO", section_style))
    invoice_data: list[list[Any]] = [[
        para("Duplicata", header_style), para("Vencimento original", header_style),
        para("Principal", header_style), para("Atraso (dias)", header_style),
        para("Multa", header_style), para("Juros", header_style),
    ]]
    for item in invoice_rows:
        invoice_data.append([
            para(item["invoice_number"], small_style), para(date_br(item["due_date"]), small_style),
            para(money(item["principal"]), small_style), para(str(item["days_overdue"]), small_style),
            para(money(item["fine"]), small_style), para(money(item["interest"]), small_style),
        ])
    invoice_table = LongTable(invoice_data, colWidths=[30 * mm, 30 * mm, 29 * mm, 24 * mm, 25 * mm, 25 * mm], repeatRows=1, hAlign="LEFT")
    invoice_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), brand_color), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5), ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5), ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
    ]))
    story.append(invoice_table)

    interest_fine = round(float(agreement["fine"]) + float(agreement["interest"]), 2)
    updated_total = round(float(agreement["principal"]) + interest_fine, 2)
    discount_percent = (float(agreement["discount"]) / interest_fine * 100) if interest_fine else 0.0
    entry_amount = float(agreement["entry_amount"] or 0)
    installment_balance = round(float(agreement["total"]) - entry_amount, 2)
    story.append(para("MEMÓRIA DE CÁLCULO", section_style))
    summary_rows = [
        [para("Principal negociado", body_style), para(money(agreement["principal"]), body_style)],
        [para(f"Multa ({percent_label(agreement['fine_percent'])} por boleto vencido)", body_style), para(money(agreement["fine"]), body_style)],
        [para(f"Juros simples ({percent_label(agreement['interest_percent'])} ao dia por boleto)", body_style), para(money(agreement["interest"]), body_style)],
        [para("Subtotal atualizado", body_style), para(money(updated_total), body_style)],
        [para(f"Desconto de {discount_percent:.2f}% sobre multa e juros", body_style), para(f"- {money(agreement['discount'])}", body_style)],
        [para("TOTAL DO ACORDO", body_style), para(money(agreement["total"]), body_style)],
        [para("Entrada", body_style), para(money(entry_amount), body_style)],
        [para("Saldo parcelado", body_style), para(money(installment_balance), body_style)],
    ]
    summary_table = Table(summary_rows, colWidths=[112 * mm, 55 * mm], hAlign="LEFT")
    summary_table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
        ("BACKGROUND", (0, 5), (-1, 5), colors.HexColor("#EFF6FF")),
        ("FONTNAME", (0, 5), (-1, 5), bold_font), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 7), ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4),
    ]))
    story.append(summary_table)

    story.append(para("CONDIÇÕES PARA PAGAMENTO", section_style))
    payments_data: list[list[Any]] = [[
        para("Tipo", header_style), para("Identificação", header_style), para("Vencimento", header_style),
        para("Valor", header_style), para("Situação", header_style),
    ]]
    for payment in payment_rows:
        kind = payment["kind"] or "Parcela"
        label = "Entrada" if kind == "Entrada" else f"Parcela {int(payment['installment_number'])}"
        payments_data.append([
            para(kind, small_style), para(label, small_style), para(date_br(payment["due_date"]), small_style),
            para(money(payment["amount"]), small_style), para("Pendente", small_style),
        ])
    payments_table = LongTable(payments_data, colWidths=[31 * mm, 32 * mm, 35 * mm, 35 * mm, 34 * mm], repeatRows=1, hAlign="LEFT")
    payments_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), brand_color), ("GRID", (0, 0), (-1, -1), 0.35, colors.HexColor("#CBD5E1")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("LEFTPADDING", (0, 0), (-1, -1), 5),
        ("RIGHTPADDING", (0, 0), (-1, -1), 5), ("TOPPADDING", (0, 0), (-1, -1), 5),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5), ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
    ]))
    story.append(payments_table)
    story.append(para("Os pagamentos devem seguir os valores e vencimentos indicados neste termo. O acordo será considerado quitado após a confirmação do pagamento integral das condições acima.", body_style))
    if agreement["notes"]:
        story.extend([para("OBSERVAÇÕES", section_style), para(agreement["notes"], body_style)])

    story.extend([
        Spacer(1, 4 * mm),
        Table(
            [[Paragraph("__________________________________<br/><br/>Credora", body_style), Paragraph("__________________________________<br/><br/>Cliente", body_style)]],
            colWidths=[85 * mm, 85 * mm], hAlign="LEFT",
        ),
    ])

    def page_footer(canvas: Any, document: Any) -> None:
        canvas.saveState()
        canvas.setStrokeColor(colors.HexColor("#CBD5E1"))
        canvas.setLineWidth(0.5)
        canvas.line(20 * mm, 15 * mm, A4[0] - 20 * mm, 15 * mm)
        canvas.setFont(normal_font, 8)
        canvas.setFillColor(colors.HexColor("#64748B"))
        canvas.drawString(20 * mm, 10 * mm, company_legal_name or company)
        canvas.drawRightString(A4[0] - 20 * mm, 10 * mm, f"Página {document.page}")
        canvas.restoreState()

    pdf = SimpleDocTemplate(
        str(output_path), pagesize=A4, rightMargin=20 * mm, leftMargin=20 * mm,
        topMargin=18 * mm, bottomMargin=22 * mm,
        title=f"Termo de Acordo - {agreement['customer_name']}",
        author=company,
    )
    pdf.build(story, onFirstPage=page_footer, onLaterPages=page_footer)
    with connect(db_path) as db:
        db.execute("UPDATE negotiations SET pdf_path=? WHERE id=?", (str(output_path), negotiation_id))
        _log(db, None, "PDF do acordo gerado", f"Acordo #{negotiation_id}: {output_path.name}.", date.today())
    return output_path


def generate_payment_proposal_pdf(
    customer: str,
    calculation: dict[str, Any],
    entry_amount: float,
    entry_due_date: date | None,
    installment_due_dates: list[date],
    contact_name: str = "",
    contact_phone: str = "",
    contact_email: str = "",
    notes: str = "",
    db_path: Path | str = DB_PATH,
) -> bytes:
    """Render a non-binding payment proposal without creating an agreement."""
    from io import BytesIO

    try:
        from reportlab.lib import colors
        from reportlab.lib.enums import TA_LEFT
        from reportlab.lib.pagesizes import A4
        from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
        from reportlab.lib.units import mm
        from reportlab.platypus import Image as PDFImage, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle
    except ImportError as error:
        raise RuntimeError("A biblioteca reportlab é necessária para gerar o PDF. Instale as dependências do requirements.txt.") from error

    output = BytesIO()
    company = str(get_setting("company_name", db_path) or "Empresa credora")
    legal_name = str(get_setting("company_legal_name", db_path) or "")
    cnpj = str(get_setting("company_cnpj", db_path) or "")
    phone = str(get_setting("company_phone", db_path) or "")
    email = str(get_setting("company_email", db_path) or "")
    address = str(get_setting("company_address", db_path) or "")
    logo_path = str(get_setting("logo_path", db_path) or "")
    brand = str(get_setting("brand_color", db_path) or "#2563EB")
    brand_color = colors.HexColor(brand) if re.fullmatch(r"#[0-9A-Fa-f]{6}", brand) else colors.HexColor("#2563EB")
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle("ProposalTitle", parent=styles["Title"], fontSize=17, leading=21, alignment=TA_LEFT, textColor=brand_color, spaceAfter=3 * mm)
    section_style = ParagraphStyle("ProposalSection", parent=styles["Heading2"], fontSize=10, leading=13, textColor=brand_color, spaceBefore=3 * mm, spaceAfter=1.5 * mm)
    body_style = ParagraphStyle("ProposalBody", parent=styles["BodyText"], fontSize=8.5, leading=11, spaceAfter=1.5 * mm)
    small_style = ParagraphStyle("ProposalSmall", parent=body_style, fontSize=7.5, leading=9)
    header_style = ParagraphStyle("ProposalHeader", parent=small_style, textColor=colors.white)

    def money(value: float) -> str:
        return "R$ " + f"{float(value):,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")

    def para(value: Any, style: Any = body_style) -> Paragraph:
        return Paragraph(html_escape(str(value)).replace("\n", "<br/>"), style)

    logo: Any = ""
    if logo_path and Path(logo_path).is_file():
        try:
            logo = PDFImage(logo_path, width=15 * mm, height=15 * mm, kind="proportional", hAlign="RIGHT")
        except (OSError, ValueError):
            logo = ""
    story: list[Any] = [Table([[para("PROPOSTA DE PAGAMENTO", title_style), logo]], colWidths=[150 * mm, 16 * mm]),
        para(f"Emitida em {date.today():%d/%m/%Y} · Proposta sujeita à aprovação do cliente e à confirmação da empresa.", small_style),
        Spacer(1, 2 * mm), para("DADOS DA EMPRESA", section_style)]
    company_lines = [f"Credora: {legal_name or company}"]
    if cnpj: company_lines.append(f"CNPJ: {cnpj}")
    if address: company_lines.append(f"Endereço: {address}")
    if phone: company_lines.append(f"Telefone: {phone}")
    if email: company_lines.append(f"E-mail: {email}")
    story.append(para("\n".join(company_lines)))
    story.append(para(f"Cliente: {customer}", section_style))
    contact_lines = [f"Responsável: {contact_name}" if contact_name else "", f"Telefone: {contact_phone}" if contact_phone else "", f"E-mail: {contact_email}" if contact_email else ""]
    if any(contact_lines): story.append(para(" · ".join(line for line in contact_lines if line)))

    story.append(para("TÍTULOS INCLUÍDOS", section_style))
    invoice_rows: list[list[Any]] = [[para("Duplicata", header_style), para("Vencimento", header_style), para("Atraso", header_style), para("Principal", header_style), para("Multa", header_style), para("Juros", header_style)]]
    invoices = overdue_invoices_for_customer(customer, db_path)
    due_lookup = dict(zip(invoices["invoice_number"].astype(str), invoices["due_date"].astype(str))) if not invoices.empty else {}
    for item in calculation["invoice_details"]:
        due_text = due_lookup.get(str(item["invoice_number"]), "")
        try: due_text = date.fromisoformat(due_text).strftime("%d/%m/%Y")
        except ValueError: pass
        invoice_rows.append([para(item["invoice_number"], small_style), para(due_text, small_style), para(f"{item['days_overdue']} dias", small_style), para(money(item["principal"]), small_style), para(money(item["fine"]), small_style), para(money(item["interest"]), small_style)])
    invoice_table = Table(invoice_rows, colWidths=[33 * mm, 26 * mm, 21 * mm, 28 * mm, 25 * mm, 28 * mm], repeatRows=1)
    invoice_table.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), brand_color), ("GRID", (0, 0), (-1, -1), .35, colors.HexColor("#CBD5E1")), ("VALIGN", (0, 0), (-1, -1), "MIDDLE"), ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]), ("LEFTPADDING", (0, 0), (-1, -1), 4), ("RIGHTPADDING", (0, 0), (-1, -1), 4), ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
    story.append(invoice_table)
    discountable = float(calculation["fine"]) + float(calculation["interest"])
    discount_percent = float(calculation["discount"]) / discountable * 100 if discountable else 0
    balance = round(float(calculation["total"]) - float(entry_amount), 2)
    story.append(para("RESUMO DA PROPOSTA", section_style))
    summary = [[para(label), para(value)] for label, value in [
        ("Principal", money(calculation["principal"])), (f"Multa ({percent_label(calculation['fine_percent'])})", money(calculation["fine"])),
        (f"Juros simples ({percent_label(calculation['interest_percent'])} ao dia)", money(calculation["interest"])),
        ("Desconto sobre multa e juros", f"{discount_percent:.2f}% · - {money(calculation['discount'])}"),
        ("Total proposto", money(calculation["total"])), ("Entrada", money(entry_amount)),
        ("Saldo parcelado", money(balance)),
    ]]
    summary_table = Table(summary, colWidths=[100 * mm, 61 * mm])
    summary_table.setStyle(TableStyle([("GRID", (0, 0), (-1, -1), .35, colors.HexColor("#CBD5E1")), ("BACKGROUND", (0, 4), (-1, 4), colors.HexColor("#EFF6FF")), ("FONTNAME", (0, 4), (-1, 4), "Helvetica-Bold"), ("LEFTPADDING", (0, 0), (-1, -1), 6), ("RIGHTPADDING", (0, 0), (-1, -1), 6), ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
    story.append(summary_table)
    story.append(para("CONDIÇÕES SUGERIDAS", section_style))
    payments = [[para("Pagamento", header_style), para("Vencimento", header_style), para("Valor", header_style)]]
    if float(entry_amount) > 0 and entry_due_date:
        payments.append([para("Entrada", small_style), para(entry_due_date.strftime("%d/%m/%Y"), small_style), para(money(entry_amount), small_style)])
    count = len(installment_due_dates)
    if count:
        cents = round(balance * 100)
        base, remainder = divmod(cents, count)
        for number, due in enumerate(installment_due_dates, start=1):
            amount = (base + (1 if number <= remainder else 0)) / 100
            payments.append([para(f"Parcela {number}", small_style), para(due.strftime("%d/%m/%Y"), small_style), para(money(amount), small_style)])
    payments_table = Table(payments, colWidths=[53 * mm, 53 * mm, 55 * mm], repeatRows=1)
    payments_table.setStyle(TableStyle([("BACKGROUND", (0, 0), (-1, 0), brand_color), ("GRID", (0, 0), (-1, -1), .35, colors.HexColor("#CBD5E1")), ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]), ("LEFTPADDING", (0, 0), (-1, -1), 5), ("RIGHTPADDING", (0, 0), (-1, -1), 5), ("TOPPADDING", (0, 0), (-1, -1), 4), ("BOTTOMPADDING", (0, 0), (-1, -1), 4)]))
    story.append(payments_table)
    story.append(para("Esta proposta não cria um acordo nem altera a situação dos boletos. A formalização ocorrerá somente após a aceitação das condições e o registro do acordo pela empresa.", small_style))
    if notes: story.extend([para("Observações", section_style), para(notes)])
    SimpleDocTemplate(output, pagesize=A4, rightMargin=20 * mm, leftMargin=20 * mm, topMargin=16 * mm, bottomMargin=18 * mm, title=f"Proposta de pagamento - {customer}", author=company).build(story)
    return output.getvalue()


def installments_frame(negotiation_id: int, db_path: Path | str = DB_PATH) -> pd.DataFrame:
    with connect(db_path) as db:
        return pd.read_sql_query(
            "SELECT id, installment_number, amount, due_date, status, kind FROM installments "
            "WHERE negotiation_id=? ORDER BY CASE WHEN kind='Entrada' THEN 0 ELSE 1 END, installment_number",
            db,
            params=(negotiation_id,),
        )


def update_agreement_installments(
    negotiation_id: int,
    updates: list[dict[str, Any]],
    db_path: Path | str = DB_PATH,
    when: date | None = None,
) -> str:
    when = when or date.today()
    if not updates:
        raise ValueError("Não há parcelas para atualizar.")
    with connect(db_path) as db:
        agreement = db.execute("SELECT client, agreement_status FROM negotiations WHERE id=?", (negotiation_id,)).fetchone()
        if not agreement:
            raise ValueError("Acordo não encontrado.")
        if agreement["agreement_status"] == "Cancelado":
            raise ValueError("Este acordo foi cancelado e não pode mais ser alterado.")
        if agreement["agreement_status"] == "Quebrado":
            raise ValueError("Este acordo está quebrado. Reative-o antes de alterar as parcelas.")
        seen = set()
        for item in updates:
            installment_id = int(item["id"])
            if installment_id in seen:
                raise ValueError("Uma parcela foi enviada mais de uma vez.")
            seen.add(installment_id)
            status = str(item["status"])
            if status not in {"Pendente", "Paga"}:
                raise ValueError("A situação da parcela deve ser Pendente ou Paga.")
            raw_due = item["due_date"]
            if isinstance(raw_due, datetime):
                due = raw_due.date()
            elif isinstance(raw_due, date):
                due = raw_due
            else:
                due = date.fromisoformat(str(raw_due))
            current = db.execute(
                "SELECT installment_number, due_date, status, paid_at FROM installments WHERE id=? AND negotiation_id=?",
                (installment_id, negotiation_id),
            ).fetchone()
            if not current:
                raise ValueError("Uma das parcelas não pertence a este acordo.")
            paid_at = when.isoformat() if status == "Paga" and current["status"] != "Paga" else current["paid_at"] if status == "Paga" else None
            if current["due_date"] != due.isoformat() or current["status"] != status or current["paid_at"] != paid_at:
                db.execute("UPDATE installments SET due_date=?, status=?, paid_at=? WHERE id=?", (due.isoformat(), status, paid_at, installment_id))
            if current["due_date"] != due.isoformat() or current["status"] != status:
                _log(db, None, "Parcela atualizada", f"Acordo #{negotiation_id}, parcela {current['installment_number']}: vencimento {due:%d/%m/%Y}, situação {status}.", when)
        rows = db.execute("SELECT status FROM installments WHERE negotiation_id=?", (negotiation_id,)).fetchall()
        all_paid = bool(rows) and all(row["status"] == "Paga" for row in rows)
        old_status = agreement["agreement_status"]
        new_status = "Concluído" if all_paid else "Ativo"
        db.execute("UPDATE negotiations SET agreement_status=? WHERE id=?", (new_status, negotiation_id))
        invoice_rows = db.execute("SELECT invoice_number FROM negotiation_invoices WHERE negotiation_id=?", (negotiation_id,)).fetchall()
        if all_paid:
            for row in invoice_rows:
                db.execute("UPDATE invoices SET status='Pago', updated_at=? WHERE invoice_number=?", (datetime.now().isoformat(timespec="seconds"), row["invoice_number"]))
                _log(db, row["invoice_number"], "Acordo quitado", f"Todas as parcelas do acordo #{negotiation_id} foram marcadas como pagas.", when)
        elif old_status == "Concluído":
            for row in invoice_rows:
                db.execute("UPDATE invoices SET status='Negociado', updated_at=? WHERE invoice_number=? AND status='Pago'", (datetime.now().isoformat(timespec="seconds"), row["invoice_number"]))
            _log(db, None, "Acordo reaberto", f"Acordo #{negotiation_id} voltou ao acompanhamento de parcelas pendentes.", when)
        return new_status


def break_agreement(
    negotiation_id: int,
    reason: str,
    db_path: Path | str = DB_PATH,
    when: date | None = None,
) -> float:
    """Encerra um acordo não cumprido e guarda à parte o saldo que falta pagar.

    Os boletos do acordo continuam baixados no banco: a dívida passa a ser o saldo remanescente.
    """
    when = when or date.today()
    reason = str(reason).strip()
    if not reason:
        raise ValueError("Informe o motivo da quebra do acordo.")
    with connect(db_path) as db:
        agreement = db.execute("SELECT client, agreement_status FROM negotiations WHERE id=?", (negotiation_id,)).fetchone()
        if not agreement:
            raise ValueError("Acordo não encontrado.")
        if agreement["agreement_status"] != "Ativo":
            raise ValueError("Somente acordos ativos podem ser marcados como quebrados.")
        pending = db.execute(
            "SELECT amount FROM installments WHERE negotiation_id=? AND status='Pendente'", (negotiation_id,)
        ).fetchall()
        if not pending:
            raise ValueError("O acordo não tem parcelas pendentes.")
        balance = _money_round(sum(row["amount"] for row in pending))
        db.execute(
            "UPDATE negotiations SET agreement_status='Quebrado', broken_at=?, broken_reason=?, remaining_amount=? WHERE id=?",
            (when.isoformat(), reason, balance, negotiation_id),
        )
        _log(
            db, None, "Acordo quebrado",
            f"Acordo #{negotiation_id} de {agreement['client']}: {len(pending)} parcela(s) pendente(s); "
            f"saldo remanescente {currency_label(balance)}. Motivo: {reason}", when,
        )
    return balance


def reactivate_broken_agreement(
    negotiation_id: int,
    db_path: Path | str = DB_PATH,
    when: date | None = None,
) -> None:
    """Desfaz a quebra: o acordo volta ao acompanhamento com as mesmas parcelas."""
    when = when or date.today()
    with connect(db_path) as db:
        agreement = db.execute("SELECT client, agreement_status FROM negotiations WHERE id=?", (negotiation_id,)).fetchone()
        if not agreement:
            raise ValueError("Acordo não encontrado.")
        if agreement["agreement_status"] != "Quebrado":
            raise ValueError("Somente acordos quebrados podem ser reativados.")
        db.execute(
            "UPDATE negotiations SET agreement_status='Ativo', broken_at=NULL, broken_reason='', remaining_amount=0 WHERE id=?",
            (negotiation_id,),
        )
        _log(db, None, "Acordo reativado", f"Acordo #{negotiation_id} de {agreement['client']} voltou ao acompanhamento de parcelas.", when)


def reset_operational_data(db_path: Path | str = DB_PATH) -> dict[str, int]:
    """Remove imported/test records while preserving app settings and templates."""
    with connect(db_path) as db:
        counts = {
            "installments": db.execute("SELECT COUNT(*) FROM installments").fetchone()[0],
            "negotiation_invoices": db.execute("SELECT COUNT(*) FROM negotiation_invoices").fetchone()[0],
            "negotiations": db.execute("SELECT COUNT(*) FROM negotiations").fetchone()[0],
            "invoices": db.execute("SELECT COUNT(*) FROM invoices").fetchone()[0],
            "customers": db.execute("SELECT COUNT(*) FROM customers").fetchone()[0],
            "history": db.execute("SELECT COUNT(*) FROM history").fetchone()[0],
            "imports": db.execute("SELECT COUNT(*) FROM import_batches").fetchone()[0],
            "cash_exclusions": db.execute("SELECT COUNT(*) FROM cash_payment_exclusions").fetchone()[0],
        }
        db.execute("DELETE FROM installments")
        db.execute("DELETE FROM negotiation_invoices")
        db.execute("DELETE FROM negotiations")
        db.execute("DELETE FROM history")
        db.execute("DELETE FROM import_batches")
        db.execute("DELETE FROM cash_payment_exclusions")
        db.execute("DELETE FROM invoice_identity_map")
        db.execute("DELETE FROM invoices")
        db.execute("DELETE FROM customers")
    return counts


def export_backup(
    destination: Path | str | None = None,
    db_path: Path | str = DB_PATH,
    filename: str | None = None,
) -> Path:
    destination = Path(destination or get_setting("backup_dir", db_path))
    destination.mkdir(parents=True, exist_ok=True)
    output = destination / (filename or f"backup_cobrancas_{date.today().isoformat()}.xlsx")
    queries = {
        "Duplicatas": "SELECT i.*, COALESCE(c.email, '') email FROM invoices i LEFT JOIN customers c ON c.customer=i.customer ORDER BY i.due_date, i.customer",
        "Identificadores": "SELECT customer AS Cliente, customer_code AS Codigo_da_empresa, source_invoice_number AS Duplicata_original, due_date AS Vencimento, emp_code AS EMP, invoice_key AS Identificador_no_sistema FROM invoice_identity_map ORDER BY customer, source_invoice_number, due_date, emp_code",
        "Clientes": "SELECT * FROM customers ORDER BY customer",
        "Historico": "SELECT * FROM history ORDER BY event_date, id",
        "Negociacoes": "SELECT * FROM negotiations ORDER BY id",
        "Boletos do acordo": "SELECT * FROM negotiation_invoices ORDER BY negotiation_id, invoice_number",
        "Parcelas": "SELECT * FROM installments ORDER BY negotiation_id, installment_number",
        "Importacoes": "SELECT * FROM import_batches ORDER BY id",
        "Titulos a vista": "SELECT * FROM cash_payment_exclusions ORDER BY last_detected, customer, source_invoice_number",
    }
    wb = Workbook()
    wb.remove(wb.active)
    with connect(db_path) as db:
        for title, query in queries.items():
            ws = wb.create_sheet(title)
            frame = pd.read_sql_query(query, db)
            ws.append(list(frame.columns))
            for row in frame.itertuples(index=False, name=None):
                ws.append([None if pd.isna(item) else item for item in row])
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor="174A72")
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for column in ws.columns:
                letter = get_column_letter(column[0].column)
                max_length = min(max((len(str(c.value or "")) for c in column), default=10) + 2, 48)
                ws.column_dimensions[letter].width = max(max_length, 12)
    wb.save(output)
    return output

