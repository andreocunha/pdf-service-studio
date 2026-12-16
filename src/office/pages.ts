/**
 * O que vale por página, igual no Word e no PowerPoint: quais são capa, a
 * imagem de fundo de cada uma e a numeração do rodapé.
 */
import type { Page } from 'puppeteer-core';

import { shoot, type Assets, type ImageData } from './assets.js';
import type { DocumentLayout, FooterNumberFormat, LayoutNode } from './layout.js';

/**
 * Capa (e contracapa): vai inteira como imagem no cabeçalho, não editável,
 * como no Studio. É capa a página cujo único bloco ocupa a página toda, ou a
 * primeira/última página com fundo próprio (diferente da vizinha) — montada
 * com vários blocos sobre a arte, encostados no pé da página.
 */
export const coverPagesOf = (layout: DocumentLayout): Set<number> => {
  const covers = new Set<number>();
  const { pages } = layout;
  const art = (t: LayoutNode | null): number => {
    if (!t) return 0;
    const own = t.k === 'img' || t.k === 'raster' || (t.k !== 'text' && (t.bgImage || t.paint)) ? t.box.w * t.box.h : 0;
    return Math.max(own, ...(t.k === 'box' ? t.kids.map(art) : [0]));
  };
  const pageArea = layout.meta.pageWidthPx * layout.meta.pageHeightPx;
  for (const p of pages) {
    const blocks = layout.blocks.filter((b) => b.page === p.index && b.tree);
    // Bloco do tamanho da página só é capa se tiver arte grande (imagem de
    // fundo/ilustração): um Sumário feito de textos e linhas vira tabela.
    if (blocks.length === 1 && blocks[0].box.h >= layout.meta.pageHeightPx * 0.9 && art(blocks[0].tree) >= 0.3 * pageArea) covers.add(p.index);
  }
  const ownBackground = (i: number, neighbour: number) =>
    pages[i]?.bgImage && pages[neighbour] && pages[i].bgImage !== pages[neighbour].bgImage;
  // Página com fundo próprio só vira "foto" se o conteúdo tiver arte (imagem
  // grande): caixas coloridas e texto (Quadro Resumo na capa) vão como tabela
  // por cima do fundo, acompanhando o texto.
  const hasArt = (i: number) => layout.blocks.filter((b) => b.page === i).some((b) => art(b.tree) >= 0.15 * pageArea);
  if (pages.length > 1 && ownBackground(0, 1) && hasArt(0)) covers.add(0);
  // Capa dos modelos do Studio e da IA: a arte (ladrilhos, formas) é o fundo
  // próprio da página e o bloco da página inteira só tem TEXTO por cima. Como
  // tabela, o texto andava no Word do Mac e o pé da capa caía numa página
  // nova (doc f55ee9fa, 02/12/2026). Com caixas, campos ou imagens no bloco
  // (capa da Caixa, 818a784f) fica tabela: o texto acompanha a caixa. Só a
  // primeira página: o sumário de página inteira continua tabela (linha 27).
  const onlyText = (t: LayoutNode | null): boolean =>
    !t || t.k === 'text'
      ? !t || !((t as { fill?: string }).fill || (t as { border?: object }).border || (t as { paint?: boolean }).paint)
      : t.k === 'box' && !(t.fill || t.border || t.paint || t.bgImage) && t.kids.every(onlyText);
  const textCover = (i: number) => {
    const blocks = layout.blocks.filter((b) => b.page === i && b.tree);
    return blocks.length === 1 && blocks[0].box.h >= layout.meta.pageHeightPx * 0.9 && onlyText(blocks[0].tree);
  };
  // Contracapa só com pouco texto: a última página do anexo, com fundo
  // próprio mas conteúdo corrido, não é capa (ia inteira pro cabeçalho).
  const chars = (i: number) => {
    let n = 0;
    const walk = (t: LayoutNode | null): void => {
      if (!t) return;
      if (t.k === 'text') n += t.paras.reduce((a, p) => a + p.runs.reduce((b, r) => b + (r.t?.length ?? 0), 0), 0);
      else if (t.k === 'box') t.kids.forEach(walk);
    };
    layout.blocks.filter((b) => b.page === i).forEach((b) => walk(b.tree));
    return n;
  };
  // Capa = sem o menu, sem número de página e com pouco texto; uma página de conteúdo de fundo
  // próprio (com menu, ou texto corrido) segue tabela, com links e marcadores.
  if (pages.length > 1 && ownBackground(0, 1) && !pages[0].nav && !pages[0].footer?.number && chars(0) <= 400 && textCover(0)) covers.add(0);
  const last = pages.length - 1;
  if (pages.length > 2 && ownBackground(last, last - 1) && chars(last) <= 150 && hasArt(last)) covers.add(last);
  return covers;
};

/**
 * Fundo de cada página. Capa: a arte da página inteira, capturada sem os
 * textos (eles vão editáveis por cima — os campos "CONTRATANTE: Dados"
 * precisam ser preenchidos). Demais páginas: a imagem de fundo do Studio,
 * desenhada pelo Chromium (o Office não desenha certo todo SVG e fundo não se
 * edita).
 */
export const pageBackgrounds = (page: Page, layout: DocumentLayout, covers: Set<number>, assets: Assets) => {
  const shots = new Map<number, ImageData>();
  /**
   * Capas capturadas com o texto do documento transparente. Em lote (`prepare`,
   * antes da montagem): o estilo entra e sai uma vez só — cada troca recalcula
   * o documento inteiro, e com uma troca por capa um documento de 100+
   * páginas estourava o prazo do Word nativo.
   */
  const captureCovers = async (indexes: number[]) => {
    await page.evaluate(`(() => {
      const style = document.createElement('style');
      style.id = 'dx-cover';
      // O rodapé do Studio (número "013/128", "Sumário") também: o Word põe o dele.
      style.textContent = '[data-dx-text], [data-dx-text] *, [data-document-footer], [data-document-footer] * { color: transparent !important; -webkit-text-fill-color: transparent !important; text-decoration-color: transparent !important; text-shadow: none !important; }';
      document.head.appendChild(style);
    })()`);
    try {
      for (const index of indexes) {
        const p = layout.pages[index];
        if (!p) continue;
        const shot = await shoot(page, { x: p.box.x, y: p.box.y, width: p.box.w, height: p.box.h });
        shots.set(index, { data: Buffer.from(shot), type: 'png' });
      }
    } finally {
      await page.evaluate(`document.getElementById('dx-cover')?.remove()`);
    }
  };
  const art = async (index: number): Promise<ImageData | null> => {
    const p = layout.pages[index];
    if (!p) return null;
    if (covers.has(index)) {
      if (!shots.has(index)) await captureCovers([index]);
      const shot = shots.get(index) ?? null;
      shots.delete(index); // já foi para o documento: não segura a memória até o fim
      return shot;
    }
    if (!p.bgImage) return null;
    const img = await assets.pageImage(p.bgImage, p.box.w, p.box.h);
    return img?.svg ? { data: img.data, type: img.type } : img;
  };
  /** Captura todas as capas de uma vez (chamar antes da montagem, fora de qualquer outra captura). */
  art.prepare = () => captureCovers([...covers].sort((a, b) => a - b));
  return art;
};

/** Diferença entre o número do Studio e a posição da página ("02/28" na 3ª página: -1). */
export type PageOffsets = { current: number; total: number; format: FooterNumberFormat; digits: number };

/** Numeração do rodapé da página: "01/12", "1" ou "Página 1 de 12" — o 1º número é a página, o 2º o total. */
export const pageNumbering = (layout: DocumentLayout, pageIndex: number): PageOffsets | null => {
  const num = layout.pages[pageIndex]?.footer?.number;
  if (!num) return null;
  const parts = num.text.match(/\d+/g) ?? [];
  const [current = pageIndex + 1, total = layout.pages.length] = parts.map(Number);
  // Zeros à esquerda até os dígitos do total, como o Studio ("036/128").
  return { current: current - (pageIndex + 1), total: total - layout.pages.length, format: num.format ?? 'page-total', digits: Math.max(2, parts[1]?.length ?? 2) };
};
