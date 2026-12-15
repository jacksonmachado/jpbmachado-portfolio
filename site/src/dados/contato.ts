// Links de contato usados no rodapé e na página /contato.
// Troque os marcadores entre colchetes pelos endereços reais.
// Enquanto um link tiver marcador, ele não aparece no site.
import { temMarcador } from './marcadores';

const todos = [
  { rotulo: 'github', descricao: 'Código dos projetos', href: 'https://github.com/jacksonmachado' },
  { rotulo: 'linkedin', descricao: 'Trajetória e formação', href: '[LINK-LINKEDIN]' },
  { rotulo: 'e-mail', descricao: 'Para estágio ou conversa sobre projetos', href: 'mailto:[E-MAIL]' },
];

export const contatos = todos.filter((c) => !temMarcador(c.href));
