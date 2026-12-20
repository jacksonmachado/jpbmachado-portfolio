# Gestão de cobranças

Aplicação local em Python + Streamlit para importar relatórios de títulos a receber do ERP, organizar cobranças, gerar rascunhos `.eml`, registrar negociações, acompanhar indicadores financeiros e produzir backups Excel.

## Iniciar no Windows

1. Instale Python 3.10 ou superior.
2. Abra o PowerShell nesta pasta.
3. Crie e ative um ambiente virtual:

   ```powershell
   py -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

4. Instale as dependências e inicie o app:

   ```powershell
   python -m pip install -r requirements.txt
   streamlit run app.py
   ```

O navegador abrirá a aplicação local. O banco é criado em `dados/cobranca.sqlite3`, e os backups diários ficam inicialmente na pasta `backups`. No botão **Configurações** da barra lateral, você pode trocar a pasta dos backups, personalizar o nome, logo e cor, cadastrar os dados da empresa e uma assinatura de e-mail com texto e imagem, escolher o tema e o tamanho do texto e ajustar a cadência dos e-mails e o prazo para encaminhar clientes à negociação.

## Experimentar com dados fictícios

Dois relatórios inventados, no formato do ERP, simulam dois dias seguidos. Com o ambiente virtual ativado:

```powershell
python -m pip install -r demonstracao/requirements.txt
python demonstracao/gerar_relatorios.py
```

Os arquivos ficam em `demonstracao/saida`, com datas calculadas a partir de hoje.

1. Em **Importar relatório ERP**, prepare o `relatorio_dia_1.xls`, baixe a planilha estruturada e confirme a **Conciliação diária**.
2. Repita com o `relatorio_dia_2.xls`. A conferência mostra quatro títulos que saíram do relatório, e serão marcados como pagos, e três novos.

Para atualizar os números mostrados no site, rode `python demonstracao/resumo_para_o_site.py`.
Ele usa um banco temporário e salva o resumo em `site/public/data/cobranca.json`.

Há também vendas à vista, que o sistema separa, e duplicatas com o mesmo número, que ele mantém distintas. Use uma instalação sem dados reais.

## Fluxo diário

1. Em **Importar relatório ERP**, abra **Preparar relatório do ERP** e carregue o arquivo padrão `.xls` de **Títulos a Receber — opção por cliente**. O sistema extrai o código e nome do cliente, o código `EMP`, `DUPLICATA`, `DT.CAD.`, `DT.VENC.` e o valor original de `VR.DUPLIC.`. Confira a prévia e baixe o `.xlsx` estruturado. Essa etapa não grava dados no sistema.
2. Em **Importar planilha estruturada**, carregue o `.xlsx` baixado para revisar a conferência e confirmar a conciliação. Títulos cuja data de cadastro seja igual ao vencimento são separados como pagamentos à vista, não entram na carteira nem na fila de e-mails e podem ser consultados no relatório **Títulos à vista (não importados)**.
3. No uso diário, deixe marcada a **Conciliação diária** e use o relatório completo, com os vencidos de todos os clientes. Ela adiciona e atualiza os títulos do arquivo, mostra os que saíram do relatório e os marca como pagos depois que você confirma. Boletos avulsos não são afetados, porque não constam no ERP. Para um arquivo incompleto, como o de um cliente só, escolha **Importar sem dar baixa**.
   Duplicatas repetidas são identificadas pelos dados do cliente, código `EMP` e vencimento. O sistema diferencia títulos com o mesmo número e datas/códigos distintos e mantém essa identificação nas próximas importações.
4. Em **Cobranças por e-mail**, use o filtro de mês/ano do vencimento para reduzir a lista. Cadastre um ou mais endereços do cliente separados por ponto e vírgula e revise a mensagem. Em cada contato, escolha livremente qualquer um dos cinco modelos; o contador mostra qual envio da sequência será registrado e o modelo 4 não exige confirmação adicional. A cadência configurada aparece como orientação, mas não bloqueia o registro de um e-mail que já foi enviado. Os botões abrem o rascunho no Outlook clássico ou Thunderbird instalados no computador, ou você pode baixar o `.eml`; a equipe confirma o envio no próprio cliente de e-mail. Todos os endereços são incluídos no campo **Para**. Se o envio falhar, selecione o registro em **E-mail enviado hoje** e marque-o como não enviado para corrigir a contagem e devolver a duplicata à fila; o motivo fica no histórico. Os cinco modelos de cobrança são editáveis. Os modelos separados de envio de proposta e termo de acordo também podem ser editados em **Modelos e etapas**.
   O texto do modelo 4 informa que o título está negativado; escolha-o apenas quando essa informação corresponder à situação real.
5. Use **Negociação** para selecionar um cliente elegível. Antes de registrar o acordo, gere uma proposta de pagamento em PDF. A tela permite preparar um e-mail com esse PDF anexado para abrir no Outlook ou Thunderbird, ou baixar como `.eml`; os textos desses dois e-mails são editáveis em **Modelos e etapas**. Após a aceitação, registre o acordo para gerar o termo definitivo. O sistema mostra todos os seus boletos vencidos em aberto quando ao menos um deles ultrapassa o prazo configurado em **Configurações** (15 dias por padrão). O cálculo aplica o desconto somente sobre multa e juros. Registre uma entrada opcional e o vencimento de cada parcela do saldo.
6. Ao registrar o acordo, o sistema gera um termo em PDF com os boletos negociados, memória de cálculo, entrada, parcelas, vencimentos, contato responsável e observações. O documento inclui discretamente a logo configurada e não exibe o número interno do acordo. Na aba **Acordos e parcelas**, prepare o e-mail do termo com o PDF anexado para abrir no Outlook ou Thunderbird, ou baixe como `.eml`. O PDF também fica disponível para baixar nessa aba e na pasta `acordos` dentro da pasta configurada para backup.
7. Em **Acordos e parcelas**, altere vencimentos, marque cada parcela como `Paga` ou `Pendente` e salve o acompanhamento. Quando todas forem pagas, o acordo e os boletos vinculados são concluídos. Para corrigir uma parcela marcada por engano, volte-a para `Pendente`: o acordo fica ativo de novo.
   No acordo, os boletos são baixados no banco, mas continuam no ERP até a quitação. Por isso, enquanto a baixa no ERP não for feita, eles seguem no relatório diário: o sistema não os cobra e, depois da quitação, avisa na importação que falta dar baixa no ERP.
   Se o cliente parar de pagar, abra **O cliente parou de pagar este acordo**, informe o motivo e registre a quebra. Os boletos continuam baixados no banco; o sistema guarda à parte o saldo das parcelas pendentes, com os detalhes do acordo, e mostra tudo no relatório **Saldos de acordos quebrados**. A quebra pode ser desfeita em **Reativar acordo**.
8. O backup Excel do dia é atualizado após importações, registros e acordos. Também pode ser gerado manualmente em **Histórico e backup**.
9. Para limpar dados usados nos testes, abra **Histórico e backup**, digite `RESETAR TESTES` na confirmação e pressione **Resetar dados**. Um backup único será salvo antes da limpeza; modelos, cadência e demais configurações são preservados.

## Boletos avulsos e baixa manual

- Em **Importar relatório ERP**, use **Cadastrar boletos avulsos** para inserir um boleto manualmente ou importar um arquivo Excel/CSV sem conciliar a lista completa. Isso serve para cobranças recebidas por depósito e não marca os demais boletos como pagos. Quando estiver vencido, o boleto entra na listagem de e-mails.
- Se o pagamento por depósito foi confirmado, use **Dar baixa manual em boleto pago**, selecione a duplicata e informe o motivo. A baixa muda a situação para paga e fica registrada no histórico. Essa confirmação prevalece caso o boleto continue aparecendo no relatório; para corrigir uma baixa indevida, cadastre novamente os mesmos dados em **Cadastro avulso**.

O alerta de negativação é exibido ao completar cinco dias corridos após o vencimento, independentemente da quantidade de mensagens enviadas. O conteúdo dos modelos é editável; valide o texto e o procedimento com a política interna da empresa antes de usar.

## Observações

- A aba **Indicadores** aceita os períodos **Todos**, **Mensal** e **Anual**. O filtro usa a data do evento relevante: vencimento para pendências, baixa para pagamentos e criação para acordos.
- A aba **Relatórios** oferece boletos em aberto, boletos pagos, negociações, parcelas de acordos, histórico de contatos e atrasos por cliente. Os relatórios podem ser filtrados por período e cliente, visualizados na tela e baixados em PDF para impressão.
- Baixas manuais entram nos indicadores e relatórios de boletos pagos pela data informada no registro da baixa.
- Execute a suíte automatizada com `python -m unittest discover -s tests -v`. Ela usa um banco temporário e não altera os dados da aplicação.

- A aplicação foi desenhada para uma pessoa operar por vez. O banco SQLite é local; compartilhe o Excel de backup, não o banco em uso simultâneo por várias pessoas.
- Os intervalos iniciais entre mensagens são 0, 2, 4 e 5 dias de atraso e podem ser ajustados em **Configurações**.
- Os contatos após os quatro e-mails são etapas indicativas configuráveis.
- A negociação calcula multa única e juros simples ao dia sobre o principal, com as taxas definidas em **Configurações** (padrão: 1% e 0,27% ao dia). Cada acordo guarda as taxas com que foi feito. O desconto incide somente sobre a multa e os juros; parcelas vencem a cada 30 dias, com diferença de centavos distribuída entre as primeiras parcelas.
- Boleto que vence no sábado ou domingo pode ser pago na segunda-feira sem encargos. Depois disso, os juros contam desde o vencimento original. Feriados ainda não são considerados.
- A ausência da duplicata em uma nova lista completa é tratada como pagamento. Se a duplicata reaparecer em uma importação posterior, ela será reaberta e registrada no histórico.

## Uso de IA

O problema é uma rotina do setor de contas a receber, e as regras foram definidas por mim. O código foi escrito com IA, sob minha direção, e conferido com testes automatizados e dados fictícios. Modelos usados: Luna, da OpenAI (no Codex), e Claude Opus 5.5, da Anthropic (no Claude Code).
