# CLAUDE.md — Portfólio de Jackson Machado

Este arquivo descreve o projeto e as regras de trabalho. Leia-o inteiro no início de cada sessão.

## 1. O projeto

Portfólio pessoal de **Jackson Machado**, formado em Física, com mestrado na área de Física da Matéria Condensada.
Proposta: **"Automação e simplificação de processos."**

O site mostra projetos práticos de contabilidade (conciliação, tributos, análise de demonstrações) feitos com Excel, Python e dados fictícios ou públicos, sempre com premissas, fontes e limitações explícitas.

- **Público principal:** recrutadores, escritórios contábeis, professores e profissionais da área.
- **Público secundário:** estudantes, atendidos pelos materiais para baixar de cada projeto (planilhas modelo, código).
- **Não é:** blog genérico, portal de notícias nem oferta de serviços contábeis.

## 2. Sobre o autor (contexto para você, Claude)

- Jackson trabalhou com simulação numérica em Fortran e Python, em ambiente Linux, e gosta de resolver problemas automatizando e simplificando processos.
- Jackson **não é contador habilitado**. O site nunca pode sugerir credenciais, experiência profissional ou uma equipe que não existem.
- **Explique o que você faz** em linguagem simples, especialmente Git, estrutura do Astro e desenvolvimento web.
- Responda sempre em **português do Brasil**.

## 3. Divisão de autoria (regra importante)

- **O site** (layout, páginas, componentes, estilo, configuração): você pode construir.
- **Os projetos de portfólio** (pasta `projetos/`): o desenvolvimento acontece pelo Claude Code. Você escreve o código; Jackson define o problema e as regras, testa e decide. Explique o que cada parte faz, para que ele consiga apresentar o projeto numa entrevista.
- **Textos técnicos** (contábeis e tributários): Jackson verifica cada afirmação contra a fonte. Nunca invente números, normas, datas ou estatísticas. Use marcadores como `[N]`, `[DATA]` ou `[FONTE]` quando faltar informação.

## 4. Tecnologia

- **Site:** Astro (Node.js LTS), HTML, CSS e JavaScript simples. Evite frameworks e dependências desnecessárias. O site deve continuar fácil de manter sem IA.
- **Projetos:** Python 3 (pandas) e Excel.
- **Integração Python → site:** os scripts rodam **localmente** e salvam resultados em JSON/CSV em `site/public/data/`, que o Astro lê. Não configurar Python no ambiente de publicação.
- **Demonstrações interativas:** JavaScript no navegador ou Pyodide (Python no navegador), quando fizer sentido. Sem servidor Python.
- **Código:** GitHub, usuário `jacksonmachado`.
- **Hospedagem:** **Cloudflare Pages** (decidido em 15/12/2026), ligada ao GitHub: cada push na `main` publica o site; outras branches geram endereços de prévia. Funções de servidor (ex.: formulário de contato) só quando houver necessidade, usando recursos da Cloudflare.
- **Marcadores no ar:** textos com `[MARCADOR]` não aparecem no site publicado; cada página esconde o trecho até ele ser preenchido.
- **Domínio:** `jpbmachado.com.br` (comprado na Hostinger; DNS a ser gerenciado pela Cloudflare).

## 5. Estrutura de pastas

```
/
├── CLAUDE.md
├── README.md
├── site/                     ← Astro
│   ├── src/
│   │   ├── layouts/          ← layout base (cabeçalho, rodapé)
│   │   ├── components/       ← cartões, tabela, etc.
│   │   ├── pages/            ← index, projetos, notas, sobre, contato
│   │   └── content/          ← projetos e notas em Markdown
│   └── public/
│       ├── data/             ← JSON/CSV gerados pelos scripts Python
│       └── downloads/        ← planilhas modelo
└── projetos/                 ← Python (regras do Jackson, código com IA)
    ├── conciliacao/          ← planejado (regras e dados prontos)
    ├── canhotos/             ← planejado (digitalização, Decreto nº 10.278/2020)
    ├── cobranca/             ← em andamento (carteira, e-mails e acordos)
    ├── simulador-cbs/        ← planejado
    └── analise-cvm/          ← planejado
```

**Foco dos projetos (decidido em 16/12/2026):** mostrar **automação** aplicada à contabilidade. Prioridade: cobrança → canhotos → conciliação (revista em 20/12/2026). Ideia guardada para depois: monitor de alterações tributárias (robô agendado; a parte com IA só numa fase posterior).

## 6. Páginas

- **Início:** chamada principal, prévia da conciliação (tabela), cartões dos projetos, Sobre + Método, notas recentes, contato.
- **Projetos:** lista de projetos com etiquetas e status (`em andamento`, `planejado`, `concluído`).
- **Página de cada projeto** (modelo fixo): o problema · dados e premissas · método (passos numerados) · trecho do código · resultado · limitações · o que eu aprendi. Lateral: ferramentas, dados, datas de publicação/revisão, **uso de IA** e referências. Botões: ver código no GitHub, baixar planilha modelo.
- **Notas:** textos curtos de estudo, com data.
- **Sobre:** apresentação, formação, interesses, linha do tempo da trajetória, foto, método de trabalho.
- **Contato:** GitHub, LinkedIn, e-mail.

## 7. Identidade visual — "Técnico escuro" (variação C aprovada)

Protótipo de referência: https://claude.ai/artifact/VfJQVpwPKKnNkj37p6W7j2 (artboards "C · Técnico escuro", "C · Celular" e "C · Página de projeto").

**Cores**
| Uso | Cor |
|---|---|
| Fundo | `#0D1117` |
| Superfície (cartões, código) | `#161B22` |
| Bordas | `#222B36` / `#30363D` |
| Texto principal | `#E6EDF3` |
| Texto secundário | `#A9B4C0` / `#C9D3DD` |
| Texto discreto (rótulos) | `#8B96A3` |
| Destaque (accent) | `#7EE2A8` (verde) — hover `#A8F0C6` |
| Atenção / pendência | `#FFB86B` |

**Tipografia** (Google Fonts)
- Texto: **IBM Plex Sans** (400, 500, 600).
- Detalhes técnicos (logo, menu, etiquetas, datas, código, números): **IBM Plex Mono** (400, 500).
- Logo: `jpbmachado_` em Plex Mono, com o `_` na cor de destaque.
- Menu em estilo de caminho: `/projetos`, `/notas`, `/sobre`, `/contato`.

**Componentes**
- Cartões: fundo `#161B22`, borda `#222B36`, raio 10px.
- Botão principal: fundo verde, texto `#0D1117`, raio 6px. Botão secundário: contorno `#30363D`.
- Etiquetas em minúsculas e Plex Mono (`python · excel`).
- Foto do Sobre em preto e branco.

**Regras**
- Responsivo de verdade: no celular, menu vira botão, botões ocupam a largura toda, cartões empilham, tabelas largas rolam horizontalmente.
- Acessibilidade: contraste mínimo 4.5:1, `<button>` e `<a>` reais, `aria-label` em botões só com ícone, áreas de toque ≥ 44px.
- Sem emojis, sem gradientes chamativos, sem efeitos exagerados. Animações discretas, se houver.
- Ícones em SVG simples (traço).

## 8. Regras de conteúdo e credibilidade

- Identificar claramente o que é exercício, simulação ou dado fictício.
- Nunca usar dados de clientes, empregadores ou terceiros.
- Citar fontes e normas, com data de consulta quando puderem mudar.
- Declarar o uso de IA em cada projeto e na página Sobre: código escrito com IA, sob direção do Jackson.
- Não oferecer serviços contábeis. O aviso sobre isso saiu do site a pedido do Jackson (18/12/2026); o rodapé diz: "Portfólio em constante evolução".
- Erros relevantes corrigidos publicamente (página ou seção de correções).

## 9. Forma de trabalhar

- **Mudanças pequenas**, uma de cada vez, com commit descritivo em português.
- Trabalhar em **branch separada** para mudanças maiores; Jackson revisa antes de juntar à `main`.
- Rodar o site localmente (`npm run dev`) e conferir antes de considerar algo pronto.
- Antes de instalar qualquer pacote novo, explique por que ele é necessário.
- **Nunca** colocar senhas, tokens ou chaves de API no código ou no repositório. Usar variáveis de ambiente da hospedagem.
- Nunca fazer `push`, publicar ou apagar arquivos sem Jackson pedir.

## 10. Primeira sessão

1. Verificar se Node.js, Python 3 e Git estão instalados (mostrar as versões).
2. Inicializar o repositório Git e criar a estrutura de pastas da seção 5.
3. Criar o projeto Astro em `site/`, com o layout base, as cores e as fontes da seção 7.
4. Montar a página inicial a partir do protótipo da variação C.
5. Rodar localmente e mostrar como abrir no navegador.
6. Criar um `README.md` curto explicando o projeto e como rodar.
