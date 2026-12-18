// Dados pessoais usados em /sobre e na página inicial.
// Itens entre colchetes são marcadores: enquanto existirem, o trecho não aparece no site.

// Foto: coloque o arquivo em site/public/ (ex.: site/public/foto.jpg)
// e troque null por '/foto.jpg'. O site deixa a foto em preto e branco.
export const foto: string | null = null;

// Formação: enquanto for null, a caixa "Formação" não aparece em /sobre.
export const formacao: string | null =
  'Mestrado na área de Física da Matéria Condensada e graduação em Física.';

// Dissertação: aparece dentro da caixa "Formação". Dados conferidos na página oficial (link).
export const dissertacao = {
  titulo: 'Propriedade mecânica de nanofios metálicos via dinâmica molecular',
  onde: 'Universidade Federal de Juiz de Fora (UFJF), 2013',
  link: 'https://repositorio.ufjf.br/handle/123456789/21791',
  resumo:
    'Simulei no computador como nanofios de ouro e prata se deformam ao serem esticados, em diferentes velocidades e temperaturas. A rigidez variou com o tamanho do fio e com a temperatura, mas não com a velocidade.',
};

// Linha do tempo: do mais recente para o mais antigo.
export const trajetoria = [
  { quando: '[ANO]', oque: 'Início deste portfólio e do primeiro projeto: conciliação bancária automatizada.' },
  { quando: '[ANO]', oque: '[MARCO] Ex.: primeiro contato com Python ou com uma disciplina que marcou.' },
];
