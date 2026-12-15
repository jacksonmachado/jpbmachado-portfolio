// Funções de apoio para buscar projetos e notas já ordenados.
import { getCollection, type CollectionEntry } from 'astro:content';

// Projeto "planejado" ainda não tem página própria; os outros têm.
export function temPagina(projeto: CollectionEntry<'projetos'>) {
  return projeto.data.status !== 'planejado';
}

export async function buscarProjetos() {
  const projetos = await getCollection('projetos');
  return projetos.sort((a, b) => a.data.ordem - b.data.ordem);
}

// Só notas publicadas (sem rascunho), da mais nova para a mais antiga.
export async function buscarNotas() {
  const notas = await getCollection('notas', (n) => !n.data.rascunho);
  return notas.sort((a, b) => b.data.data.getTime() - a.data.data.getTime());
}

// Ex.: 15/12/2026
export function formatarData(data: Date) {
  return data.toLocaleDateString('pt-BR', { timeZone: 'UTC' });
}
