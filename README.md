# jpbmachado — portfólio

**Automação e simplificação de processos.**

Portfólio de Jackson Machado, formado em Física, com mestrado na área de Física da
Matéria Condensada. Projetos práticos de automação aplicada a rotinas contábeis, feitos
com Excel, Python e dados fictícios ou públicos, sempre com premissas, fontes e
limitações explícitas.

Portfólio em constante evolução: [jpbmachado.com.br](https://jpbmachado.com.br)

## Estrutura

```
site/       site em Astro (páginas, layout, estilo)
projetos/   projetos em Python (conciliacao, canhotos, cobranca, simulador-cbs, analise-cvm)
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

O código dos projetos e do site é escrito com IA, sob minha direção: eu defino o problema, as
regras e o que precisa ser testado, confiro os resultados e decido o que entra. Cada projeto
declara como a IA foi usada.
