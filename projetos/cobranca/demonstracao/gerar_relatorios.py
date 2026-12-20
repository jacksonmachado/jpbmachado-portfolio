"""Gera dois relatórios fictícios de títulos vencidos, no formato .xls lido pelo sistema.

Uso:  python demonstracao/gerar_relatorios.py

Os arquivos simulam dois dias seguidos. As datas são calculadas a partir de hoje,
para que os atrasos façam sentido em qualquer época. Clientes, números e valores
são inventados.
"""

from __future__ import annotations

from datetime import date, timedelta
from pathlib import Path

PASTA_SAIDA = Path(__file__).resolve().parent / "saida"

# código no ERP -> nome (todos trazem "Exemplo" para deixar claro que são fictícios)
CLIENTES = {
    1001: "Padaria Exemplo do Bairro",
    1002: "Mercado Exemplo Azul",
    1003: "Oficina Exemplo Central",
    1004: "Farmácia Exemplo da Praça",
    1005: "Papelaria Exemplo Nova",
    1006: "Restaurante Exemplo da Serra",
    1007: "Construtora Exemplo Norte",
    1008: "Livraria Exemplo do Centro",
    1009: "Pet Shop Exemplo Amigo",
    1010: "Confecções Exemplo Sul",
    1011: "Autopeças Exemplo Rápida",
    1012: "Floricultura Exemplo Verde",
}

# Em que relatório o título aparece
DOIS_DIAS = (1, 2)
SO_DIA_1 = (1,)  # foi pago: some do relatório do dia 2
SO_DIA_2 = (2,)  # venceu ontem: só entra no relatório do dia 2

# (cliente, empresa, duplicata, dias de atraso hoje, prazo em dias, valor, relatórios)
# Prazo zero = cadastro igual ao vencimento, ou seja, venda à vista.
TITULOS = [
    (1001, 1, "5101A", 3, 28, 480.00, DOIS_DIAS),
    (1001, 1, "5140A", 2, 28, 512.35, SO_DIA_1),
    (1002, 1, "5077A", 33, 30, 1250.00, DOIS_DIAS),
    (1002, 1, "5077B", 3, 60, 1250.00, DOIS_DIAS),
    (1002, 2, "5118A", 8, 28, 893.40, SO_DIA_1),
    (1003, 1, "4980A", 62, 30, 2300.00, DOIS_DIAS),
    (1003, 1, "4980B", 32, 60, 2300.00, DOIS_DIAS),
    (1003, 1, "4980C", 2, 90, 2300.00, DOIS_DIAS),
    (1004, 1, "5125A", 6, 28, 675.90, DOIS_DIAS),
    (1004, 1, "5150A", 1, 28, 340.00, SO_DIA_2),
    (1005, 2, "5051A", 18, 28, 215.75, DOIS_DIAS),
    (1005, 2, "5133A", 4, 28, 198.20, SO_DIA_1),
    (1006, 1, "4902A", 90, 30, 3120.00, DOIS_DIAS),
    (1006, 1, "4955A", 71, 28, 1480.60, DOIS_DIAS),
    (1006, 1, "5012A", 45, 28, 990.00, DOIS_DIAS),
    (1007, 2, "5060A", 27, 30, 7850.00, DOIS_DIAS),
    (1007, 2, "5129A", 5, 30, 4200.00, DOIS_DIAS),
    (1008, 1, "5090A", 12, 28, 367.80, DOIS_DIAS),
    (1008, 1, "5142A", 2, 28, 154.90, DOIS_DIAS),
    (1009, 1, "5099A", 10, 28, 289.00, SO_DIA_1),
    (1009, 1, "5151A", 1, 28, 305.50, SO_DIA_2),
    # Mesmo número de duplicata em clientes diferentes
    (1010, 1, "5066A", 22, 30, 1735.00, DOIS_DIAS),
    (1011, 2, "5066A", 15, 30, 620.00, DOIS_DIAS),
    # Mesmo número e mesmo cliente, com vencimentos diferentes
    (1011, 2, "5110A", 39, 28, 450.00, DOIS_DIAS),
    (1011, 2, "5110A", 9, 58, 450.00, DOIS_DIAS),
    (1012, 1, "5136A", 4, 28, 132.00, DOIS_DIAS),
    (1012, 1, "5152A", 1, 28, 148.00, SO_DIA_2),
    # Vendas à vista: o sistema separa e não cobra
    (1001, 1, "5138A", 3, 0, 96.50, DOIS_DIAS),
    (1008, 1, "5141A", 2, 0, 59.90, DOIS_DIAS),
    (1012, 1, "5153A", 1, 0, 75.00, SO_DIA_2),
]


def titulos_do_dia(dia: int) -> list[tuple]:
    return [titulo for titulo in TITULOS if dia in titulo[6]]


def gerar_relatorio(dia: int, destino: Path, hoje: date | None = None) -> Path:
    """Escreve o relatório do dia 1 (ontem) ou do dia 2 (hoje)."""
    import xlwt

    hoje = hoje or date.today()
    emissao = hoje - timedelta(days=2 - dia)
    negrito = xlwt.easyxf("font: bold on")
    data = xlwt.easyxf(num_format_str="DD/MM/YYYY")
    moeda = xlwt.easyxf(num_format_str="#,##0.00")
    codigo_cliente = xlwt.easyxf("font: bold on", num_format_str="00000000")
    codigo_empresa = xlwt.easyxf(num_format_str="000")

    pasta = xlwt.Workbook(encoding="utf-8")
    folha = pasta.add_sheet("Relatorio")
    for coluna, largura in enumerate((12, 14, 14, 14, 16)):
        folha.col(coluna).width = 256 * largura

    folha.write(0, 0, "TÍTULOS A RECEBER - OPÇÃO: POR CLIENTE", negrito)
    folha.write(1, 0, f"DADOS FICTÍCIOS PARA DEMONSTRAÇÃO - emitido em {emissao:%d/%m/%Y}")
    for coluna, titulo in enumerate(("EMP", "DUPLICATA", "DT.CAD.", "DT.VENC.", "VR.DUPLIC.")):
        folha.write(3, coluna, titulo, negrito)

    linha = 4
    for codigo, nome in CLIENTES.items():
        titulos = [titulo for titulo in titulos_do_dia(dia) if titulo[0] == codigo]
        if not titulos:
            continue
        folha.write(linha, 0, codigo, codigo_cliente)
        folha.write(linha, 1, nome, negrito)
        linha += 1
        for _cliente, empresa, duplicata, atraso, prazo, valor, _dias in titulos:
            vencimento = hoje - timedelta(days=atraso)
            folha.write(linha, 0, empresa, codigo_empresa)
            folha.write(linha, 1, duplicata)
            folha.write(linha, 2, vencimento - timedelta(days=prazo), data)
            folha.write(linha, 3, vencimento, data)
            folha.write(linha, 4, valor, moeda)
            linha += 1
        folha.write(linha, 0, "TOTAL CLIENTE", negrito)
        folha.write(linha, 4, sum(titulo[5] for titulo in titulos), moeda)
        linha += 2

    destino.parent.mkdir(parents=True, exist_ok=True)
    pasta.save(str(destino))
    return destino


def main() -> None:
    for dia in (1, 2):
        arquivo = gerar_relatorio(dia, PASTA_SAIDA / f"relatorio_dia_{dia}.xls")
        print(f"{arquivo.name}: {len(titulos_do_dia(dia))} títulos")
    print(f"Pasta: {PASTA_SAIDA}")


if __name__ == "__main__":
    main()
