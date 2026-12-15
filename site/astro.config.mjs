// @ts-check
import { defineConfig } from 'astro/config';

// https://astro.build/config
export default defineConfig({
  site: 'https://jpbmachado.com.br',
  markdown: {
    shikiConfig: {
      // Cores dos trechos de código. "github-dark-default" tem comentários
      // num cinza mais claro, com contraste suficiente no fundo escuro.
      theme: 'github-dark-default',
    },
  },
});
