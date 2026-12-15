# jpbmachado — portfólio

**Contabilidade e automação, aprendidas em público.**

Portfólio de Jackson Machado, estudante de Ciências Contábeis. Projetos práticos de
conciliação, tributos e análise de demonstrações, feitos com Excel, Python e dados
fictícios ou públicos, sempre com premissas, fontes e limitações explícitas.

Portfólio em construção; não ofereço serviços contábeis.

## Estrutura

```
site/       site em Astro (páginas, layout, estilo)
projetos/   projetos em Python (conciliacao, simulador-cbs, analise-cvm)
```

Os scripts de `projetos/` rodam no computador e salvam resultados em
`site/public/data/`, que o site lê.

## Como rodar o site

Pré-requisito: [Node.js](https://nodejs.org/) (versão LTS).

```bash
cd site
npm install      # só na primeira vez: baixa o Astro
npm run dev      # abre em http://localhost:4321
```

Outros comandos (dentro de `site/`):

- `npm run build` gera a versão final em `site/dist/`
- `npm run preview` mostra essa versão final no navegador

## Uso de IA

IA como tutora e revisora. Os projetos de `projetos/` são de minha autoria.
