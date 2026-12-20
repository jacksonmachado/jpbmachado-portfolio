---
titulo: Gestão de cobranças
resumo: "Relatório de títulos vencidos do ERP transformado em carteira por faixa de atraso, fila de e-mails de cobrança, acordos com multa e juros calculados e relatórios em PDF."
etiquetas: [python, streamlit, contas a receber]
status: em andamento
ordem: 1

descricao: "Programa que lê o relatório diário de títulos vencidos do ERP, mostra o que cobrar no dia, prepara os e-mails, calcula os acordos e aponta o que foi pago. Roda no próprio computador."
ferramentas: Python (pandas) · Streamlit · SQLite · Excel · PDF
dados: Fictícios. Clientes, números e valores inventados para a demonstração
usoIA: "O problema é uma rotina do setor de contas a receber, e as regras foram definidas por mim. O código foi escrito com IA, sob minha direção, e conferido com testes automatizados e dados fictícios. Modelos usados: Luna, da OpenAI (no Codex), e Claude Opus 5.5, da Anthropic (no Claude Code)."
github: https://github.com/jacksonmachado/jpbmachado-portfolio/tree/main/projetos/cobranca
publicado: 2026-12-20
aprendi: "[ESCREVER: o que foi difícil, o que você faria diferente]"
---

## O problema

Cobrar clientes em atraso é uma rotina do setor de contas a receber. O ERP entrega a lista de
títulos vencidos, mas o resto costuma ser feito à mão: ver quem já recebeu e-mail, decidir quem
cobrar hoje, calcular multa e juros, montar o acordo e acompanhar as parcelas.

São tarefas repetidas todos os dias, em que é fácil cobrar um boleto já pago ou esquecer um cliente.

<figure>
  <a href="/imagens/cobranca/painel.webp"><img src="/imagens/cobranca/painel.webp" width="1920" height="1245" loading="lazy" alt="Painel do programa com as tarefas do dia: 20 e-mails para enviar, 6 clientes para negociação e 12 alertas de negativação, com as listas de cobranças e de boletos em alerta." /></a>
  <figcaption>Painel com as tarefas do dia. Todos os clientes são fictícios. Toque na imagem para ampliar.</figcaption>
</figure>

## Dados e premissas

- Dois relatórios fictícios simulam dois dias seguidos, no mesmo formato de planilha do ERP.
- O relatório é diário e traz todos os títulos vencidos, de todos os clientes. Por isso, o título que some do relatório é considerado pago, depois de uma conferência na tela.
- Título com vencimento igual à data de cadastro é venda à vista e fica fora da cobrança.
- As taxas são configuráveis. No exemplo, multa de 1% e juros simples de 0,27% ao dia, contados desde o vencimento.
- Boleto que vence no sábado ou no domingo pode ser pago na segunda-feira sem encargos.
- No acordo, o desconto vale só sobre multa e juros, nunca sobre o valor original.

## Método

1. Ler o relatório do ERP e transformá-lo em uma tabela organizada.
2. Separar as vendas à vista e diferenciar duplicatas que têm o mesmo número.
3. Comparar com o dia anterior: o que entrou, o que continua e o que saiu.
4. Montar a fila de e-mails conforme os dias de atraso e preparar os rascunhos. O envio é sempre feito por uma pessoa.
5. Calcular a proposta de acordo, gerar o termo em PDF e acompanhar cada parcela.
6. Resumir a carteira em indicadores e relatórios, com um backup diário em Excel.

## Trecho do código

O centro da conciliação diária: o que estava em aberto e não está mais no relatório recebe baixa, e
cada baixa fica registrada no histórico.

```python
# Boletos avulsos não constam no ERP: a ausência deles não indica pagamento.
prior_open = {row["invoice_number"] for row in db.execute("SELECT invoice_number FROM invoices WHERE status='Aberto' AND manual_entry=0")}
now = datetime.now().isoformat(timespec="seconds")
for invoice in prior_open - current:
    db.execute("UPDATE invoices SET status='Pago', updated_at=? WHERE invoice_number=?", (now, invoice))
    _log(db, invoice, "Marcada como paga", f"Não constou no relatório completo do ERP na conciliação: {filename}.", reconcile_date)
    paid += 1
```

## Resultado

- **26** títulos no relatório do segundo dia
- **4** pagos, identificados pela ausência
- **3** novos na carteira
- **3** vendas à vista separadas

Ao fim do segundo dia fictício, a carteira tem 23 boletos em aberto, somando R$ 33.115,45. Nas
imagens, três deles já foram reunidos em um acordo de R$ 6.199,69, em duas parcelas.

<figure>
  <a href="/imagens/cobranca/indicadores.webp"><img src="/imagens/cobranca/indicadores.webp" width="1920" height="1590" loading="lazy" alt="Tela de indicadores: R$ 27.524,85 vencidos em aberto, R$ 1.892,95 pagos e R$ 6.199,69 negociados, com gráficos de atraso por faixa e de clientes com maior valor vencido." /></a>
  <figcaption>Indicadores da carteira, com o atraso separado por faixa.</figcaption>
</figure>

<figure>
  <a href="/imagens/cobranca/acordo.webp"><img src="/imagens/cobranca/acordo.webp" width="1920" height="1290" loading="lazy" alt="Tela de um acordo: três boletos com dias de atraso, multa e juros de cada um, e as duas parcelas com vencimento e situação." /></a>
  <figcaption>Um acordo, com a multa e os juros de cada boleto e o controle das parcelas.</figcaption>
</figure>

O programa tem 60 testes automatizados, que conferem as regras de baixa, encargos, acordos e
leitura dos relatórios.

## Limitações

- Feriados ainda não entram no cálculo dos encargos, só os fins de semana.
- A baixa depende de o relatório estar completo. Para um arquivo parcial, é preciso escolher a importação sem baixa.
- O leitor foi feito para um formato de relatório. Outro ERP exigiria adaptação.
- O saldo de um acordo quebrado fica registrado à parte, mas ainda não gera uma nova cobrança.
- Foi pensado para uma pessoa usar por vez.
