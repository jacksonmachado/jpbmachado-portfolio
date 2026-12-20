// Coleções de conteúdo: o Astro lê os arquivos Markdown de src/content/
// e confere se o "cabeçalho" (frontmatter, entre os ---) de cada um tem os campos abaixo.
// Se faltar um campo obrigatório, o site avisa o erro na hora de rodar.
import { defineCollection } from 'astro:content';
import { glob } from 'astro/loaders';
import { z } from 'astro/zod';

const projetos = defineCollection({
  loader: glob({ pattern: '**/*.md', base: './src/content/projetos' }),
  schema: z.object({
    // Usados no cartão e na página
    titulo: z.string(),
    resumo: z.string(), // frase curta do cartão
    etiquetas: z.array(z.string()),
    status: z.enum(['em andamento', 'planejado', 'concluído']),
    ordem: z.number(), // posição na lista (1 aparece primeiro)

    // Usados só na página do projeto
    descricao: z.string().optional(), // texto de abertura; se faltar, usa o resumo
    ferramentas: z.string().optional(), // ex.: "Python (pandas) · Excel"
    dados: z.string().optional(), // de onde vêm os dados
    publicado: z.coerce.date().optional(), // AAAA-MM-DD
    revisado: z.coerce.date().optional(), // AAAA-MM-DD
    usoIA: z.string().optional(), // como a IA foi usada neste projeto
    aprendi: z.string().optional(), // "O que eu aprendi"; com marcador, só aparece no computador
    referencias: z
      .array(
        z.object({
          titulo: z.string(),
          url: z.string().optional(),
          consultado: z.coerce.date().optional(), // data de consulta, AAAA-MM-DD
        }),
      )
      .default([]),
    github: z.string().optional(), // link da pasta do projeto no GitHub
    planilha: z.string().optional(), // ex.: /downloads/conciliacao-modelo.xlsx
  }),
});

const notas = defineCollection({
  loader: glob({ pattern: '**/*.md', base: './src/content/notas' }),
  schema: z.object({
    titulo: z.string(),
    resumo: z.string().optional(),
    data: z.coerce.date(), // formato AAAA-MM-DD
    rascunho: z.boolean().default(false), // rascunhos não aparecem no site
  }),
});

export const collections = { projetos, notas };
