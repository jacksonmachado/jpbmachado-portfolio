// Dados pessoais usados em /sobre e na página inicial.
// Itens entre colchetes são marcadores: enquanto existirem, o trecho não aparece no site.

// Foto: coloque o arquivo em site/public/ (ex.: site/public/foto.jpg)
// e troque null por '/foto.jpg'. O site deixa a foto em preto e branco.
export const foto: string | null = null;

// Formação: enquanto for null, a caixa "Formação" não aparece em /sobre.
// Para mostrar, troque null pelo texto entre aspas, ex.: 'Graduação em ..., em andamento.'
export const formacao: string | null = null;

// Linha do tempo: do mais recente para o mais antigo.
export const trajetoria = [
  { quando: '[ANO]', oque: 'Início deste portfólio e do primeiro projeto: conciliação bancária automatizada.' },
  { quando: '[ANO]', oque: '[MARCO] Ex.: primeiro contato com Python ou com uma disciplina que marcou.' },
];
