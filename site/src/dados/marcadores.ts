// Marcadores são lembretes do que falta preencher, como [E-MAIL] ou [Primeiro passo.].
// Regra: texto entre colchetes que começa com letra maiúscula.
// Não contam: links do Markdown, como [texto](https://...),
// nem código como df["valor"] (começa com aspas).
// O site esconde qualquer trecho que ainda tenha marcador.
const MARCADOR = /\[[A-ZÀ-Ú][^\]\n]*\](?![(\[:])/;

export function temMarcador(texto?: string | null) {
  return texto ? MARCADOR.test(texto) : false;
}
