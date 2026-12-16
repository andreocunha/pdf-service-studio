/**
 * Imagens do Word e do PowerPoint nativos: download (um por URL), SVG e WebP
 * redesenhados pelo Chromium, recorte "cover" como no Studio e capturas de
 * pedaços da página de render (pintura que o Office não desenha).
 */
import type { Page } from 'puppeteer-core';

import { closeNow, getBrowser } from '../browser.js';
import type { Box, DocumentLayout, LayoutNode } from './layout.js';

export type ImageData = { data: Buffer; type: 'png' | 'jpg' | 'gif' | 'bmp'; svg?: Buffer; aspect?: number };

export type Assets = {
  image: (src: string, w: number, h: number) => Promise<ImageData | null>;
  raster: (id: number, box: Box) => Promise<ImageData | null>;
  /** Só a pintura da caixa (fundo, gradiente, borda, sombra, cantos), sem o conteúdo. */
  paint: (id: number) => Promise<ImageData | null>;
  /** Tudo do elemento menos o texto (bloco complexo). */
  backdrop: (id: number, clip: Box) => Promise<ImageData | null>;
  /**
   * Fundo de slide: a página (cor e imagem de fundo dela) com só estas peças
   * — `alone` sem os filhos (a moldura do Figma), `whole` inteiras (painéis,
   * ilustrações por baixo do texto).
   */
  layers: (pageIndex: number, alone: number[], whole: number[], clip: Box) => Promise<ImageData | null>;
  /** Fundo de página raster: recorte "cover" como no Studio. */
  pageImage: (src: string, w: number, h: number) => Promise<ImageData | null>;
  /**
   * Prepara de antemão, em paralelo, as imagens do documento (download, SVG
   * e WebP redesenhados) — a montagem pede uma por vez e, num documento
   * grande (centenas de imagens), a fila estourava o prazo do nativo e o
   * download caía no iLovePDF. Não espera: quem montar acha tudo no cache.
   * `skipPages`: capas (vão em foto, as imagens delas não são pedidas).
   * Devolve o `stop`, para chamar quando a montagem terminar ou falhar.
   */
  warm: (layout: DocumentLayout, skipPages?: Set<number>) => () => void;
};

/** Quantas imagens preparadas ao mesmo tempo (cada SVG/WebP abre uma aba no Chromium). */
const WARM_CONCURRENCY = 6;

/** Proporção do desenho de um SVG (viewBox, ou largura/altura). */
const svgAspect = (svg: Buffer): number | undefined => {
  const head = svg.toString('utf8', 0, 4000).match(/<svg[^>]*>/)?.[0] ?? '';
  const vb = head.match(/viewBox=["']\s*[-\d.]+[\s,]+[-\d.]+[\s,]+([\d.]+)[\s,]+([\d.]+)/);
  if (vb && +vb[1] && +vb[2]) return +vb[1] / +vb[2];
  const w = parseFloat(head.match(/\swidth=["']([\d.]+)/)?.[1] ?? '');
  const h = parseFloat(head.match(/\sheight=["']([\d.]+)/)?.[1] ?? '');
  return w && h ? w / h : undefined;
};

/** Resolução das imagens rasterizadas (capa, fallback de SVG). */
export const SCALE = 2;

const typeOf = (contentType: string, url: string): ImageData['type'] | 'svg' | null => {
  if (/svg/.test(contentType) || /\.svg(\?|$)/i.test(url)) return 'svg';
  if (/png/.test(contentType)) return 'png';
  if (/jpe?g/.test(contentType)) return 'jpg';
  if (/gif/.test(contentType)) return 'gif';
  return null;
};

/** SVG → PNG no próprio Chromium (fundo transparente), pro Word que não lê SVG. */
/** Aba auxiliar que fecha na hora se a exportação for cancelada. */
const helperTab = async (signal?: AbortSignal) => {
  signal?.throwIfAborted();
  const tab = await (await getBrowser()).newPage();
  const onAbort = () => void closeNow(tab);
  signal?.addEventListener('abort', onAbort, { once: true });
  // Cancelado enquanto a aba abria: o evento já passou.
  if (signal?.aborted) {
    signal.removeEventListener('abort', onAbort);
    await closeNow(tab);
    signal.throwIfAborted();
  }
  return {
    tab,
    close: async () => {
      signal?.removeEventListener('abort', onAbort);
      await tab.close().catch(() => undefined);
    },
  };
};

const svgToPng = async (svg: Buffer, w: number, h: number, signal?: AbortSignal): Promise<Buffer> => {
  const { tab: page, close } = await helperTab(signal);
  try {
    await page.setViewport({ width: Math.ceil(w), height: Math.ceil(h), deviceScaleFactor: SCALE });
    const src = `data:image/svg+xml;base64,${svg.toString('base64')}`;
    await page.setContent(
      `<html><body style="margin:0;background:transparent"><img src="${src}" style="display:block;width:${w}px;height:${h}px"></body></html>`,
      { waitUntil: 'load' },
    );
    return Buffer.from(await page.screenshot({ type: 'png', omitBackground: true, clip: { x: 0, y: 0, width: w, height: h } }));
  } finally {
    await close();
  }
};

/** Largura × altura de PNG/JPEG pelo cabeçalho (sem decodificar). */
const rasterSize = (data: Buffer, type: string): { w: number; h: number } | null => {
  if (type === 'png' && data.length > 24) return { w: data.readUInt32BE(16), h: data.readUInt32BE(20) };
  if (type !== 'jpg') return null;
  for (let i = 2; i + 9 < data.length; ) {
    if (data[i] !== 0xff) return null;
    const marker = data[i + 1];
    const len = data.readUInt16BE(i + 2);
    if (marker >= 0xc0 && marker <= 0xcf && ![0xc4, 0xc8, 0xcc].includes(marker)) {
      return { w: data.readUInt16BE(i + 7), h: data.readUInt16BE(i + 5) };
    }
    i += 2 + len;
  }
  return null;
};

/**
 * Imagem raster redesenhada pelo Chromium no tamanho da caixa, a partir dos
 * bytes já baixados (data URL — sem segundo download nem URL no HTML), com o
 * enquadramento do Studio: o Word estica a imagem até a caixa (o editor
 * recorta com cover) e não lê WebP (a importação do Studio converte fotos
 * para WebP — o fundo sumia no .docx). `cover` sai em JPEG (fundo opaco,
 * arquivo menor); `contain` em PNG (preserva transparência).
 */
const redraw = async (data: Buffer, mime: string, w: number, h: number, fit: 'cover' | 'contain', signal?: AbortSignal): Promise<ImageData | null> => {
  if (signal?.aborted) return null;
  const { tab, close } = await helperTab(signal);
  try {
    await tab.setViewport({ width: Math.ceil(w), height: Math.ceil(h), deviceScaleFactor: SCALE });
    await tab.setContent(
      `<html><body style="margin:0;background:transparent"><img style="display:block;width:${w}px;height:${h}px;object-fit:${fit};object-position:center"></body></html>`,
    );
    const ok = await tab.evaluate(
      `new Promise((done) => { const i = document.querySelector('img'); i.onload = () => done(i.naturalWidth > 0); i.onerror = () => done(false); i.src = ${JSON.stringify(`data:${mime};base64,${data.toString('base64')}`)}; setTimeout(() => done(false), 15000); })`,
    );
    if (!ok) return null;
    const clip = { x: 0, y: 0, width: w, height: h };
    return fit === 'cover'
      ? { data: Buffer.from(await tab.screenshot({ type: 'jpeg', quality: 88, clip })), type: 'jpg' }
      : { data: Buffer.from(await tab.screenshot({ type: 'png', omitBackground: true, clip })), type: 'png' };
  } catch {
    return null;
  } finally {
    await close();
  }
};

/**
 * Captura um pedaço da página de render (coordenadas do documento). Rola até
 * ele e captura só a tela: com captureBeyondViewport o Chromium redesenha a
 * superfície do documento inteiro a cada captura — ~1s por captura num
 * documento de 100+ páginas (bem mais no servidor), e o Word nativo estourava
 * o prazo e caía no iLovePDF. Pedaço maior que a tela: do jeito antigo.
 */
export const shoot = async (
  page: Page,
  area: { x: number; y: number; width: number; height: number },
  options: { omitBackground?: boolean } = {},
): Promise<Uint8Array> => {
  // O mesmo arredondamento que o Puppeteer aplica antes de recortar pela tela.
  const x = Math.round(area.x);
  const y = Math.round(area.y);
  const clip = { x, y, width: Math.round(area.width + area.x - x), height: Math.round(area.height + area.y - y) };
  const inView = (await page.evaluate(`(() => {
    const c = ${JSON.stringify(clip)};
    const v = window.visualViewport;
    if (!v || c.width > v.width || c.height > v.height) return false;
    window.scrollTo(c.x + c.width > v.width ? c.x : 0, c.y);
    return c.x >= v.pageLeft && c.y >= v.pageTop && c.x + c.width <= v.pageLeft + v.width && c.y + c.height <= v.pageTop + v.height;
  })()`)) as boolean;
  return page.screenshot({ type: 'png', omitBackground: options.omitBackground, captureBeyondViewport: !inView, clip });
};

/** `signal`: exportação cancelada (prazo estourado) — nada novo começa, abas auxiliares fecham. */
export const makeAssets = (page: Page, signal?: AbortSignal): Assets => {
  const cache = new Map<string, Promise<ImageData | null>>();
  // Um download por URL, mesmo com a imagem em vários tamanhos/usos.
  const downloads = new Map<string, Promise<{ data: Buffer; mime: string } | null>>();
  const download = (src: string) => {
    let hit = downloads.get(src);
    if (!hit) {
      hit = (async () => {
        try {
          const res = await fetch(src, { signal: signal ? AbortSignal.any([signal, AbortSignal.timeout(15_000)]) : AbortSignal.timeout(15_000) });
          if (!res.ok) return null;
          return { data: Buffer.from(await res.arrayBuffer()), mime: (res.headers.get('content-type') ?? '').split(';')[0].trim() };
        } catch {
          return null;
        }
      })();
      downloads.set(src, hit);
    }
    return hit;
  };
  const cached = (key: string, make: () => Promise<ImageData | null>) => {
    let hit = cache.get(key);
    if (!hit) {
      // Cancelado: falha (o montador para), em vez de seguir com tudo vazio.
      hit = signal?.aborted
        ? Promise.reject(signal.reason)
        : make().catch((err) => {
            if (signal?.aborted) throw err;
            return null;
          });
      hit.catch(() => undefined);
      cache.set(key, hit);
    }
    return hit;
  };
  const image = (src: string, w: number, h: number) =>
    cached(`${src}|${Math.round(w)}x${Math.round(h)}`, async () => {
      const got = await download(src);
      if (!got) return null;
      const type = typeOf(got.mime, src);
      // O navegador desenha o SVG sem distorcer (preserveAspectRatio); o Word estica até a caixa.
      if (type === 'svg') return { svg: got.data, data: await svgToPng(got.data, w, h, signal), type: 'png', aspect: svgAspect(got.data) };
      if (type) return { data: got.data, type };
      // WebP e afins: o Word não lê — vai como PNG desenhado pelo Chromium.
      return /^image\//.test(got.mime) ? redraw(got.data, got.mime, w, h, 'contain', signal) : null;
    });
  /** Fundo de página raster: recorte "cover" como no Studio. PNG/JPEG que já
   *  têm a proporção da página vão como estão (sem reamostrar). */
  const pageImage = (src: string, w: number, h: number) =>
    cached(`page|${src}|${Math.round(w)}x${Math.round(h)}`, async () => {
      const got = await download(src);
      if (!got) return null;
      const type = typeOf(got.mime, src);
      if (type === 'svg') return image(src, w, h);
      // JPEG com EXIF pode estar girado (orientação): só o Chromium desenha certo.
      const rotated = type === 'jpg' && got.data.subarray(0, 65536).includes(Buffer.from('Exif\0\0'));
      if ((type === 'png' || type === 'jpg') && !rotated) {
        const size = rasterSize(got.data, type);
        if (size && Math.abs(size.w / size.h - w / h) <= 0.02 * (w / h)) return { data: got.data, type };
      }
      return /^image\//.test(got.mime) ? redraw(got.data, got.mime, w, h, 'cover', signal) : null;
    });
  /**
   * Captura só o elemento, com fundo transparente: o resto da página some
   * (o texto por cima da arte de um banner sairia duplicado — ele já vai
   * editável no Word; o fundo da página já está no cabeçalho). `alone`: só a
   * pintura da própria caixa, sem os filhos; `notext`: tudo menos o texto
   * (bloco complexo — o texto vai editável por cima da captura).
   */
  /** Área da captura com pelo menos 1px (a linha de 1px do Figma escalada fica com 0,55px e o Chrome recusa). */
  const shotArea = (b: Box) => ({ x: b.x, y: b.y, width: Math.max(1, b.w), height: Math.max(1, b.h) });
  const capture = async (id: number, mode: 'all' | 'alone' | 'notext', clip?: Box): Promise<ImageData | null> => {
    signal?.throwIfAborted();
    const alone = mode === 'alone';
    // Caixa do elemento na página (como o el.screenshot do Puppeteer, que capturava além da tela).
    const rect = (await page.evaluate(
      `(() => { const e = document.querySelector('[data-dx="${id}"]'); if (!e) return null; if (!e.getClientRects().length) return 'hidden'; const r = e.getBoundingClientRect(); return { x: r.left + scrollX, y: r.top + scrollY, width: r.width, height: r.height }; })()`,
    )) as { x: number; y: number; width: number; height: number } | 'hidden' | null;
    if (!rect) return null;
    if (rect === 'hidden' || !rect.width || !rect.height) throw new Error(`Node ${id} is empty or not visible`);
    await page.evaluate(`(() => {
      const target = document.querySelector('[data-dx="${id}"]');
      // Uma regra de CSS esconde tudo e só o que aparece ganha marca: mexer
      // no estilo de cada elemento do documento (100 mil+ num de 160 páginas)
      // a cada captura estourava o prazo do Word nativo. O que já estava
      // escondido continua escondido (texto oculto não aparece na captura).
      target.setAttribute('data-dx-show', '');
      if (!${alone}) for (const e of target.querySelectorAll('*')) if (getComputedStyle(e).visibility === 'visible') e.setAttribute('data-dx-show', '');
      const hide = document.createElement('style');
      hide.id = 'dx-hide';
      hide.textContent = 'body *:not([data-dx-show]) { visibility: hidden !important; } [data-dx-show] { visibility: visible !important; }';
      document.head.appendChild(hide);
      // A página do PDF força "html, body { background: white !important }": só inline !important ganha.
      for (const e of [document.documentElement, document.body]) { e.setAttribute('data-dx-bg', e.style.background); e.style.setProperty('background', 'transparent', 'important'); }
      if (${mode === 'notext'}) {
        const style = document.createElement('style');
        style.id = 'dx-notext';
        style.textContent = '[data-dx-text], [data-dx-text] * { color: transparent !important; -webkit-text-fill-color: transparent !important; text-decoration-color: transparent !important; text-shadow: none !important; }';
        document.head.appendChild(style);
      }
      if (${alone}) {
        // Só a pintura: texto solto direto dentro da caixa também some (ele vai editável por cima).
        const style = document.createElement('style');
        style.id = 'dx-alone';
        // Sem mexer em "color": borda/sombra em currentColor sumiriam junto.
        style.textContent = '[data-dx="${id}"] { -webkit-text-fill-color: transparent !important; text-decoration-color: transparent !important; text-shadow: none !important; }';
        document.head.appendChild(style);
      }
    })()`);
    try {
      const data = Buffer.from(await shoot(page, clip ? shotArea(clip) : rect, { omitBackground: true }));
      return { data, type: 'png' as const };
    } finally {
      await page.evaluate(`(() => {
        for (const e of document.querySelectorAll('[data-dx-show]')) e.removeAttribute('data-dx-show');
        document.getElementById('dx-hide')?.remove();
        for (const e of [document.documentElement, document.body]) { e.style.removeProperty('background'); e.style.background = e.getAttribute('data-dx-bg') || ''; e.removeAttribute('data-dx-bg'); }
        document.getElementById('dx-notext')?.remove();
        document.getElementById('dx-alone')?.remove();
      })()`);
    }
  };
  // Peça repetida em toda página (a casinha do "Voltar ao menu" em cada
  // seção da AKAD): mesma marcação, mesmo tamanho e mesma herança = mesma
  // imagem. Uma captura só — 90 capturas repetidas custavam ~25s num
  // documento de 130 páginas e estouravam o prazo do Word nativo.
  const rasters = new Map<string, Promise<ImageData | null>>();
  /** Captura do elemento; recortada quando a caixa é só o pedaço visível (enfeite que passa da borda do card). */
  const raster = async (id: number, box: Box) => {
    const seen = (await page.evaluate(
      `(() => {
        const e = document.querySelector('[data-dx="${id}"]');
        if (!e) return null;
        const r = e.getBoundingClientRect();
        let op = 1;
        for (let a = e; a && a !== document.body; a = a.parentElement) op *= Number(getComputedStyle(a).opacity);
        // Estilo herdado (cor de tema por variável, fonte) entra na chave: mesma
        // marcação em seções de cores diferentes não pode virar a mesma imagem.
        const look = [e, ...e.querySelectorAll('*')].map((k) => {
          const cs = getComputedStyle(k);
          return [cs.color, cs.backgroundColor, cs.backgroundImage, cs.borderColor, cs.fill, cs.stroke, cs.fontFamily, cs.fontSize, cs.fontWeight, cs.lineHeight, cs.letterSpacing].join(',');
        }).join(';');
        const html = e.outerHTML.replace(/ data-dx(-[a-z]+)?="[^"]*"/g, '');
        return { full: { x: r.left + scrollX, y: r.top + scrollY, w: r.width, h: r.height }, sig: [html, look, op].join('|') };
      })()`,
    )) as { full: Box; sig: string } | null;
    const full = seen?.full;
    const cut = full && (['x', 'y', 'w', 'h'] as const).some((k) => Math.abs(full[k] - box[k]) > 0.5);
    if (!seen) return capture(id, 'all', cut ? box : undefined);
    // A fração de pixel da posição muda o serrilhado e o arredondamento do
    // recorte (54 × 52 em vez de 54 × 54): só reaproveita a foto idêntica.
    const frac = (v: number) => (v - Math.floor(v)).toFixed(1);
    const key = [seen.sig, full!.w.toFixed(1), full!.h.toFixed(1), frac(box.x), frac(box.y), frac(box.x + box.w), frac(box.y + box.h), cut ? [box.x - full!.x, box.y - full!.y, box.w, box.h].map((v) => v.toFixed(1)).join(',') : ''].join('|');
    let shot = rasters.get(key);
    if (!shot) {
      shot = capture(id, 'all', cut ? box : undefined);
      rasters.set(key, shot);
      shot.catch(() => rasters.delete(key));
    }
    return shot;
  };
  const paint = (id: number) => capture(id, 'alone');
  const backdrop = (id: number, clip: Box) => capture(id, 'notext', clip);
  const layers = async (pageIndex: number, alone: number[], whole: number[], clip: Box): Promise<ImageData | null> => {
    signal?.throwIfAborted();
    await page.evaluate(`(() => {
      // Mesma técnica da captura: uma regra esconde tudo, só o que aparece ganha marca.
      const show = (e) => e && e.setAttribute('data-dx-show', '');
      show(document.querySelector('[data-page-index="${pageIndex}"]'));
      for (const id of ${JSON.stringify(alone)}) show(document.querySelector('[data-dx="' + id + '"]'));
      for (const id of ${JSON.stringify(whole)}) {
        const e = document.querySelector('[data-dx="' + id + '"]');
        if (!e) continue;
        show(e);
        for (const k of e.querySelectorAll('*')) show(k);
      }
      const hide = document.createElement('style');
      hide.id = 'dx-hide';
      hide.textContent = 'body *:not([data-dx-show]) { visibility: hidden !important; } [data-dx-show] { visibility: visible !important; }';
      document.head.appendChild(hide);
      for (const e of [document.documentElement, document.body]) { e.setAttribute('data-dx-bg', e.style.background); e.style.setProperty('background', 'transparent', 'important'); }
      // Texto solto direto na moldura vai editável por cima: fora da imagem.
      const style = document.createElement('style');
      style.id = 'dx-alone';
      style.textContent = ${JSON.stringify(alone.map((id) => `[data-dx="${id}"]`).join(', ') || ':not(*)')} + ' { -webkit-text-fill-color: transparent !important; text-decoration-color: transparent !important; text-shadow: none !important; }';
      document.head.appendChild(style);
    })()`);
    try {
      const shot = await shoot(page, shotArea(clip), { omitBackground: true });
      return { data: Buffer.from(shot), type: 'png' };
    } finally {
      await page.evaluate(`(() => {
        for (const e of document.querySelectorAll('[data-dx-show]')) e.removeAttribute('data-dx-show');
        document.getElementById('dx-hide')?.remove();
        for (const e of [document.documentElement, document.body]) { e.style.removeProperty('background'); e.style.background = e.getAttribute('data-dx-bg') || ''; e.removeAttribute('data-dx-bg'); }
        document.getElementById('dx-alone')?.remove();
      })()`);
    }
  };
  const warm = (layout: DocumentLayout, skipPages = new Set<number>()) => {
    let stopped = false;
    const jobs: { key: string; src: string; run: () => Promise<ImageData | null> }[] = [];
    const seen = new Set<string>();
    const add = (key: string, src: string, run: () => Promise<ImageData | null>) => {
      if (seen.has(key)) return;
      seen.add(key);
      jobs.push({ key, src, run });
    };
    // Os mesmos pedidos (URL e tamanho) que a montagem faz: é a chave do cache.
    const walk = (n: LayoutNode | null | undefined) => {
      if (!n) return;
      if (n.k === 'img') add(`${n.src}|${Math.round(n.box.w)}x${Math.round(n.box.h)}`, n.src, () => image(n.src, n.box.w, n.box.h));
      if (n.k !== 'box') return;
      if (n.bgImage && /\.svg(\?|$)/i.test(n.bgImage)) {
        const src = n.bgImage;
        add(`${src}|${Math.round(n.box.w)}x${Math.round(n.box.h)}`, src, () => image(src, n.box.w, n.box.h));
      }
      n.kids.forEach(walk);
    };
    for (const [i, p] of layout.pages.entries()) {
      walk(p.nav?.tree);
      const src = p.bgImage;
      if (src && !skipPages.has(i)) add(`page|${src}|${Math.round(p.box.w)}x${Math.round(p.box.h)}`, src, () => pageImage(src, p.box.w, p.box.h));
    }
    for (const b of layout.blocks) if (!skipPages.has(b.page)) walk(b.tree);
    let next = 0;
    const worker = async () => {
      while (next < jobs.length && !stopped && !signal?.aborted) {
        const job = jobs[next++];
        const got = await job.run().catch(() => null);
        // Falhou na pré-carga (rede, Chromium ocupado): sai do cache, e a
        // montagem tenta de novo quando pedir — a pré-carga nunca tira imagem do documento.
        if (!got && cache.get(job.key)) {
          cache.delete(job.key);
          downloads.delete(job.src);
        }
      }
    };
    for (let i = 0; i < Math.min(WARM_CONCURRENCY, jobs.length); i++) void worker();
    return () => {
      stopped = true;
    };
  };
  return { image, raster, paint, backdrop, pageImage, layers, warm };
};
