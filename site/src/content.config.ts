// Coleções de conteúdo: o Astro lê os arquivos Markdown de src/content/
// e confere se o "cabeçalho" (frontmatter, entre os ---) de cada um tem os campos abaixo.
// Se faltar um campo obrigatório, o site avisa o erro na hora de rodar.
import { defineCollection } from 'astro:content';
import { glob } from 'astro/loaders';
import { z } from 'astro/zod';

const projetos = defineCollection({
  loader: glob({ pattern: '**/*.md', base: './src/content/projetos' }),
  schema: z.object({
    titulo: z.string(),
    resumo: z.string(),
    etiquetas: z.array(z.string()),
    status: z.enum(['em andamento', 'planejado', 'concluído']),
    ordem: z.number(), // posição na lista (1 aparece primeiro)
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
