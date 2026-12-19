# Conciliação bancária automatizada

**Status:** em andamento. Regras e dados fictícios prontos; código ainda não escrito.

Compara o extrato do banco com os títulos baixados no ERP (contas a pagar e a receber) e
separa o que bate, o que precisa ser conferido e o que está pendente.

Todos os dados deste projeto são fictícios.

## O problema

Já vi essa conferência ser feita à mão, com anotações em caderno. Além de demorada, ela abre
espaço para erros e para informações que passam despercebidas.

Um caso típico é o pagamento adiantado: o cliente deposita antes de o pedido ser faturado e,
como pode passar muito tempo entre o depósito e a nota, o valor acaba esquecido.

A ideia é deixar os casos óbvios com o script e reservar a atenção da pessoa para as dúvidas e
as pendências.

## Entrada e saída

**Entrada:** três planilhas com colunas fixas.

| Planilha | Colunas |
|---|---|
| Extrato | data, histórico, valor |
| Contas a receber (baixadas) | título, cliente, data da baixa, valor |
| Contas a pagar (baixadas) | título, fornecedor, data da baixa, valor |

- O título é o número da NF seguido da letra da parcela: `1234A`, `1234B`. Ele é lido como
  texto, não como número.
- No contas a pagar, dois fornecedores podem ter o mesmo número de NF. O que identifica o título
  é o fornecedor junto com o número.
- No extrato, as saídas são negativas. Os valores do contas a pagar têm o sinal invertido antes
  da comparação.

**Saída:** a lista de lançamentos, cada um com a sua situação e, quando for `conferir`, o motivo.

## Dados de teste

A pasta `dados/` tem 40 casos fictícios de fevereiro de 2026:

| Situação | Casos |
|---|---|
| `ok` | 22 |
| `conferir` (mais de um candidato) | 6 |
| `conferir` (fora do prazo) | 5 |
| `só no extrato` | 4 |
| `só no ERP` | 3 |

- `extrato.csv`, `contas_receber.csv` e `contas_pagar.csv` são as entradas.
- `dias_sem_expediente.csv` traz os dias em que os bancos não abriram, além de sábados e domingos.
- `gabarito.csv` diz o resultado esperado de cada caso e em que linha de cada planilha ele está
  (a linha 1 é o cabeçalho). Serve para testar o script, que não deve lê-lo como entrada.

Os arquivos usam ponto e vírgula como separador, vírgula decimal e data no formato dia/mês/ano.

## Regras

Só são comparados lançamentos de mesmo valor e mesmo sinal. Os dias são contados em dias úteis.

| Situação | Quando |
|---|---|
| `ok` | um único candidato, com até 1 dia útil de diferença |
| `conferir` (mais de um candidato) | mais de um lançamento possível, em qualquer um dos lados |
| `conferir` (fora do prazo) | um único candidato, com 2 a 5 dias úteis de diferença |
| `só no extrato` | nenhum candidato no ERP em até 5 dias úteis |
| `só no ERP` | nenhum candidato no extrato em até 5 dias úteis |

**Por que 1 dia útil?** A conciliação é feita todo dia útil. O normal é o lançamento aparecer no
banco no mesmo dia ou na conferência seguinte. Contar em dias úteis cobre o fim de semana: o que
foi baixado na sexta e caiu na segunda tem 1 dia de diferença, não 3.

**Por que até 5 dias úteis?** É uma semana de trabalho. Sem esse limite, uma cobrança mensal de
valor fixo poderia ser ligada à do mês seguinte. O número é um ponto de partida e será revisto
com os testes.

**Por que o script não escolhe sozinho na dúvida?** Um erro silencioso é pior do que uma
pendência a mais. A pendência custa um minuto de alguém; a ligação errada esconde o problema.

## O que cada pendência pode indicar

- **`só no extrato`:** o dinheiro entrou ou saiu e ninguém deu baixa. Exemplos: tarifa bancária,
  pagamento adiantado, PIX sem identificação.
- **`só no ERP`:** houve a baixa, mas o dinheiro não passou por essa conta. Exemplos: baixa
  errada, em dobro ou em outra conta.

## Fora da versão 1

- Leitura de PDF, formatos de bancos diferentes e escolha dos campos.
- Títulos em aberto: só têm o vencimento, e o cliente pode pagar em outra data.
- Ligação de um pagamento adiantado com a nota emitida depois.
- Pendências que passam de um dia para o outro.
- Vários títulos pagos de uma vez e títulos pagos em parte.
- Uso do texto do histórico para desempatar candidatos.

## Limitações

- O script precisa da lista de dias sem expediente bancário. Na versão 1, ela é informada à mão.
- Lançamentos próximos do início ou do fim do período podem aparecer como pendentes porque o
  par está fora do arquivo.

## Uso de IA

IA como tutora e revisora. As regras foram definidas por mim, em conversa com a IA, que redigiu
este README a partir do meu rascunho e das minhas decisões. Os dados fictícios e o gabarito
foram gerados pela IA a partir dessas regras.
