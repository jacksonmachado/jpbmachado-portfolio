"""Processa os dois dias fictícios e salva o resumo mostrado na página inicial do site.

Uso, na pasta projetos/cobranca:  python demonstracao/resumo_para_o_site.py

Usa um banco temporário: não lê nem altera os dados da aplicação.
"""

from __future__ import annotations

import io
import json
import sys
import tempfile
from datetime import date
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import Cobranca as core  # noqa: E402
import gerar_relatorios as demo  # noqa: E402

DESTINO = Path(__file__).resolve().parents[3] / "site" / "public" / "data" / "cobranca.json"
COLUNAS = {
    "customer": "Cliente",
    "customer_code": "Código da empresa",
    "emp_code": "EMP",
    "invoice": "Duplicata",
    "due": "Vencimento",
    "amount": "Valor da duplicata",
}


def montar_resumo(pasta: Path) -> dict:
    banco = pasta / "demonstracao.sqlite3"
    core.initialize(banco)
    for dia in (1, 2):
        arquivo = demo.gerar_relatorio(dia, pasta / f"dia_{dia}.xls")
        titulos = core.read_erp_report(io.BytesIO(arquivo.read_bytes()))
        a_prazo, a_vista = core.split_cash_titles(titulos)
        entrada = core.import_statement(a_prazo, COLUNAS, arquivo.name, db_path=banco, file_hash=str(dia), reconcile_missing=False)
        baixa = core.reconcile_statement(a_prazo, COLUNAS, arquivo.name, db_path=banco)
    faixas = core.aging_summary(banco)
    return {
        "gerado_em": date.today().isoformat(),
        "faixas": [
            {"faixa": faixa, "boletos": int(linha["Boletos"]), "valor": round(float(linha["Valor (R$)"]), 2)}
            for faixa, linha in faixas.iterrows()
        ],
        "em_aberto": int(faixas["Boletos"].sum()),
        "valor_em_aberto": round(float(faixas["Valor (R$)"].sum()), 2),
        # Conciliação do segundo dia
        "titulos_no_relatorio": len(titulos),
        "a_vista": len(a_vista),
        "novos": int(entrada["added"]),
        "baixados": int(baixa["paid"]),
    }


if __name__ == "__main__":
    with tempfile.TemporaryDirectory() as temporaria:
        resumo = montar_resumo(Path(temporaria))
    DESTINO.write_text(json.dumps(resumo, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"Resumo salvo em {DESTINO}")
