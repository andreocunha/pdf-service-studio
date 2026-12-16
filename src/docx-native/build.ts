/**
 * Layout do documento (extract.js) → Word no padrão da Lex
 * (LEXDESIGN-ReceitinhasDaLex): tudo que é visual é tabela sem borda, nada
 * flutua no corpo, numeração é automática, títulos têm estilo, fundo e capa
 * moram no cabeçalho (não editáveis), seção nova só quando o fundo muda
 * (quebra de página + seção contínua).
 *
 * Como a estrutura sai de uma árvore com posições reais (inclusive modelos
 * com posição absoluta), a montagem é por fatiamento geométrico: faixas
 * horizontais vazias separam linhas, faixas verticais separam colunas
 * (células de tabela). Caixa com fundo/borda/padding vira célula com
 * sombreamento/borda/margem.
 */
import {
  AlignmentType,
  BorderStyle,
  Bookmark,
  Document,
  ExternalHyperlink,
  Footer,
  Header,
  HeadingLevel,
  HeightRule,
  HorizontalPositionRelativeFrom,
  ImageRun,
  InternalHyperlink,
  LevelFormat,
  LevelSuffix,
  LineRuleType,
  Paragraph,
  SectionType,
  Tab,
  TabStopType,
  Table,
  TableCell,
  TableLayoutType,
  TableRow,
  TextRun,
  VerticalAlign,
  VerticalMergeType,
  VerticalPositionRelativeFrom,
  WidthType,
  type IBorderOptions,
  type ISectionOptions,
  type ParagraphChild,
} from 'docx';

import type { Assets, ImageData } from '../office/assets.js';
import { fitLetterSpacing, type Face, type FontResolver } from '../office/fonts.js';
import { isOneLine, type Box, type DocumentLayout, type LayoutNode, type Para, type Run } from '../office/layout.js';
import { pageNumbering, type PageOffsets } from '../office/pages.js';

// ---------------------------------------------------------------------------
// Unidades
// ---------------------------------------------------------------------------

/** 1 px CSS = 15 twips (1/20 pt; 96 px = 72 pt). */
const tw = (px: number) => Math.max(0, Math.round(px * 15));
/** Tamanho de fonte: px CSS → meio-ponto. */
const halfPt = (px: number) => Math.max(2, Math.round(px * 1.5));
/** Tamanho (px) com que o Word desenha a fonte de `px`: o arredondado a meio ponto. */
const wordPx = (px: number) => halfPt(px) / 1.5;
/** px CSS → EMU (DrawingML). */
const emu = (px: number) => Math.round(px * 9525);

// ---------------------------------------------------------------------------
// Representação intermediária (mutável; vira docx no fim)
// ---------------------------------------------------------------------------

type Stroke = { w: number; color: string; style?: 'dashed' | 'dotted' };
type CardShadow = { x: number; y: number; blur: number; spread: number; color: string; alpha: number };
/** Forma arredondada a montar no index.ts, no lugar dos marcadores LexRoundOpen/Close-<id>. */
export type RoundShape = {
  w: number;
  h: number;
  radius: number;
  fill?: string;
  line?: Stroke;
  shadow?: CardShadow;
  adj: number;
  /** Forma com o conteúdo dentro: margem interna (esquerda, direita, cima, baixo). */
  inset?: [number, number, number, number];
  /** Plano B: forma solta atrás do texto, na posição (x, y) do primeiro parágrafo da célula. */
  back?: boolean;
  x?: number;
  y?: number;
  /** Sombra sem reservar espaço em volta (pílula do menu no cabeçalho: não cabia na célula). */
  flush?: boolean;
};
type RunIR =
  | { kind: 'text'; text: string; run: Run; face: Face | null; spacing?: number }
  | { kind: 'br' }
  | { kind: 'tab' }
  | { kind: 'img'; image: ImageData; w: number; h: number };
type PIR = {
  kind: 'p';
  runs: RunIR[];
  /** Parte do espaço antes que só compensa o corte do Word em cima da linha apertada (no topo de célula o Word não corta). */
  tight?: number;
  align?: 'left' | 'center' | 'right' | 'both';
  indentLeft?: number;
  indentRight?: number;
  /** Deslocamento do marcador de lista (o texto quebra alinhado, o marcador fica no vão). */
  hanging?: number;
  spaceBefore?: number;
  spaceAfter?: number;
  line?: { value: number; rule: 'auto' | 'exact' | 'atLeast' };
  numbering?: { ref: string; level: number; instance?: number };
  bookmark?: string;
  /** `space`: vão do texto até a linha (px; o Word vai até 31pt). */
  borderBottom?: Stroke & { space?: number };
  borderTop?: Stroke;
  /** Barra à esquerda (`space`: vão até o texto; `inner`: padding de cima/baixo dentro dela, px). */
  borderLeft?: Stroke & { space: number; inner: [number, number] };
  pageBreakBefore?: boolean;
  /** Formatação da marca de parágrafo — é dela que o número automático herda a fonte. */
  mark?: { run: Run; face: Face | null };
  heading?: 1 | 2 | 3;
  /** Mantém com o próximo (título de capítulo não fica sozinho no pé da página). */
  spacer?: number;
  /** Parágrafo que só segura imagem: fonte mínima na marca (sem folga de descendente). */
  tiny?: boolean;
  /** Sombreamento do parágrafo (fundo do selo do número). */
  shade?: string;
  /** Caixa do parágrafo (quadro pintado dentro de um card): borda nos quatro lados, vão até o texto em px (cima, direita, baixo, esquerda). */
  box?: { pad: [number, number, number, number]; line: Stroke };
  /** Parágrafo-vão que cresce: tamanho da fonte da marca (meio-ponto). */
  grow?: number;
  /** Linha em branco no estilo Normal (fonte e entrelinha do corpo de texto): o espaço entre tópicos. */
  blank?: boolean;
  /** Espaçador entre dois blocos: a cor da página embaixo dele (vira linha dessa cor se as tabelas em volta se juntarem); 'art' = imagem de fundo. */
  under?: string;
  /** Estilo-marcador trocado no index.ts (abre/fecha a forma arredondada). */
  marker?: string;
  /** Âncora da forma arredondada atrás da célula (plano B, round.ts). */
  back?: number;
  /** Capa: entrelinha fixa (ver frozenLine). */
  frozen?: boolean;
  /** Entrelinha do Studio (px) do parágrafo de várias linhas: a fixa da capa usa ela. */
  studio?: number;
  /** Texto que no Studio ficou numa linha só. */
  single?: boolean;
  /** Paradas de tabulação à esquerda (px, da borda da área do texto). */
  tabs?: number[];
};
type CellIR = {
  width: number;
  /** Espaço vazio entre colunas (recebe enfeites tirados do corte). */
  gap?: boolean;
  /** Arte atrás do conteúdo (banner com gradiente/ilustração): imagem ancorada na célula, atrás do texto. */
  backdrop?: { image: ImageData; w: number; h: number; x?: number; y?: number; front?: boolean; center?: boolean };
  fill?: string;
  /** Fiapo encostado num card pintado: a cor dele se ninguém (a caixa de fora) pintar antes. */
  notch?: string;
  borders?: Partial<Record<'top' | 'right' | 'bottom' | 'left', Stroke>>;
  /** Card de canto arredondado: vira forma arredondada com o conteúdo dentro (técnica da Lex Design). */
  round?: { radius: number; shadow?: CardShadow; square?: CellIR['borders'] };
  margins?: [number, number, number, number];
  vAlign?: 'top' | 'center' | 'bottom';
  /** Mesclagem vertical: começa aqui / continua a de cima. */
  vmerge?: 'restart' | 'continue';
  /** Largura que o desenho da célula pede (a bola entre dois cards): tirada dos vizinhos. */
  want?: number;
  children: OutIR[];
};
/**
 * `fit`: no Studio o conteúdo já ocupa a altura toda da linha — no Word ela
 * sai sem altura definida ("Especificar altura" desmarcado), pra crescer e
 * encolher com o texto. Sem `fit` (sobra embaixo, altura mínima, conteúdo
 * centralizado), a altura do Studio fica como "Pelo menos".
 */
type TIRRow = { height?: number; cells: CellIR[]; exact?: boolean; fit?: boolean };
type TIR = { kind: 't'; width: number; indent: number; rows: TIRRow[] };
type OutIR = PIR | TIR;

// ---------------------------------------------------------------------------
// Contexto
// ---------------------------------------------------------------------------

type Ctx = {
  /** Quantos caracteres saíram em cada face/tamanho — a mais usada vira o estilo Normal. */
  usage: Map<string, number>;
  fonts: FontResolver;
  assets: Assets;
  used: Set<Face>;
  pending: Promise<void>[];
  /** Formatos de lista manual ("i)", "(a)", "1.") → numeração do Word. */
  lists: Map<string, { format: ListFormat; before: string; after: string; suffix: 'nothing' | 'space' }>;
  /** Sequência em andamento: o próximo "ii)" continua a lista do "i)". */
  seq: { key: string; value: number; instance: number } | null;
  instances: number;
  /** Lista do Figma (grupo do extrator) → instância da numeração: cada lista recomeça em 1. */
  figmaLists: Map<number, number>;
  /** Onde a numeração de cláusulas do Word está (1.2.3 → [1, 2, 3]). */
  clauses: number[];
  /** Instância da numeração de cláusulas: muda quando o Studio recomeça em 1 (anexo). */
  clauseInstance?: number;
  /** Estilo de cada nível da lista de cláusulas ('' = 1.2.3), fixado pelo primeiro uso. */
  clauseFormats: (string | undefined)[];
};

type ListFormat = 'lowerRoman' | 'upperRoman' | 'lowerLetter' | 'upperLetter' | 'decimal';

// ---------------------------------------------------------------------------
// Geometria
// ---------------------------------------------------------------------------

const TOL = 0.75;
const bottom = (b: Box) => b.y + b.h;
const right = (b: Box) => b.x + b.w;
/**
 * Só fundo ou borda viram célula. Padding sozinho não: a posição dos filhos
 * já vem medida, e uma tabela a mais só somaria margem.
 */
const decorated = (n: LayoutNode) =>
  (n.k === 'box' || n.k === 'text') && Boolean((n as { fill?: string }).fill || (n as { border?: object }).border || (n as { paint?: boolean }).paint);

type Decorated = { id: number; box: Box; fill?: string; border?: CellIR['borders']; paint?: boolean; radius?: number; uneven?: boolean; shadow?: CardShadow[] };
/** Canto arredondado que vale forma (≥ 4px; menos que isso, canto reto não se nota). */
const rounded = (n: { radius?: number; uneven?: boolean; paint?: boolean }) => (n.radius ?? 0) >= 4 && !n.paint && !n.uneven;

/**
 * Como a caixa se pinta no Word: sempre no preenchimento/borda da própria
 * célula (padrão da equipe: a estrutura acompanha o texto quando alguém
 * digita; forma atrás da tabela desmonta). Canto arredondado é ignorado —
 * tabela do Word não arredonda. Só o que célula não pinta (gradiente, sombra,
 * imagem) vai como a pintura capturada, atrás do texto, colada no canto da
 * célula (margem esquerda descontada).
 */
const paintOf = async (n: Decorated, margins: number[], ctx: Ctx): Promise<Partial<CellIR>> => {
  if (n.paint) {
    const image = await ctx.assets.paint(n.id);
    if (image) return { backdrop: { image, w: n.box.w, h: n.box.h, x: -(margins[3] ?? 0), y: 0 } };
  }
  // Sombra sólida deslocada (card "carimbado", sem desfoque): borda grossa
  // da cor dela à direita e embaixo — célula não tem sombra, e tabela
  // embrulhando o card fere o padrão de uma tabela por estrutura.
  const hard = n.shadow?.length === 1 ? n.shadow[0] : undefined;
  const square =
    n.fill && hard && hard.blur < 0.5 && hard.spread < 0.5 && hard.alpha > 0.99 && hard.x >= 1 && hard.y >= 1 && hard.x <= 8 && hard.y <= 8
      ? { ...n.border, right: { w: hard.x, color: hard.color }, bottom: { w: hard.y, color: hard.color } }
      : undefined;
  // Canto arredondado: forma arredondada com o conteúdo dentro (round.ts);
  // `square` é a pintura de canto reto se a célula não puder virar forma.
  if (rounded(n) && (n.fill || n.border)) return { fill: n.fill, borders: n.border, round: { radius: n.radius!, shadow: n.shadow?.[0], square } };
  return { fill: n.fill, borders: square ?? n.border };
};

const isLine = (n: LayoutNode) => n.k === 'shape' && n.box.h <= 2.5 && n.box.w > n.box.h * 4;
const contains = (outer: Box, inner: Box) =>
  inner.x >= outer.x - TOL && inner.y >= outer.y - TOL && right(inner) <= right(outer) + TOL && bottom(inner) <= bottom(outer) + TOL;

const hasText = (n: LayoutNode): boolean => n.k === 'text' || (n.k === 'box' && n.kids.some(hasText));

/**
 * Padding da caixa como margem da célula — encolhido onde o conteúdo vaza
 * (texto "nowrap" maior que a caixa, como o valor "R$ 9.800,00"): no Studio
 * ele passa por cima do padding; no Word quebraria a linha.
 */
const cellPadding = (box: Box, pad: number[], kids: LayoutNode[]): [number, number, number, number] => {
  const items = leaves(kids);
  if (!items.length) return [pad[0], pad[1], pad[2], pad[3]];
  const content = union(items);
  const leftRoom = content.x - box.x;
  const rightRoom = right(box) - right(content);
  // Conteúdo encostado na borda (texto que ocupa a largura exata): 3px de
  // folga — qualquer arredondamento do Word quebraria a linha.
  // Quando passa do padding (texto "nowrap" vazando), ou texto de uma linha
  // encostado (aba do menu). Texto que quebra linha encostado é o normal —
  // tirar 3px ali fazia caber uma palavra a mais por linha no Word.
  const oneLine = items.every((n) => n.k !== 'text' || isOneLine(n));
  const tight = rightRoom < pad[1] - 0.5 || (oneLine && rightRoom <= pad[1] + 1) ? 3 : 0;
  return [pad[0], Math.max(0, Math.min(pad[1], rightRoom) - tight), pad[2], Math.max(0, Math.min(pad[3], leftRoom))];
};

/** Caixas sem decoração não existem no Word: os filhos sobem pro pai. */
const flatten = (nodes: LayoutNode[]): LayoutNode[] =>
  nodes.flatMap((n) => {
    if (n.k !== 'box' || decorated(n) || n.bgImage) return [n];
    // Composição ocupa, na vertical, o lugar do conteúdo dela (a coluna de
    // 216px com uma bola de 48px no meio); na horizontal, o lugar dela no
    // fluxo (a bola vaza pros cards vizinhos, mas a coluna tem 24px).
    if (smallRoundArt(n)) return [n];
    if (complexRoot(n) || rowFlex(n)) {
      const c = union(leaves(n.kids).length ? leaves(n.kids) : [n]);
      return [{ ...n, box: { x: n.box.x, w: n.box.w, y: c.y, h: c.h } }];
    }
    return flatten(n.kids);
  });

const roundish = (k: LayoutNode) =>
  (k.k === 'box' || k.k === 'shape') && (k.radius ?? 0) >= 0.45 * Math.min(k.box.w, k.box.h) && Boolean((k as { fill?: string }).fill || (k as { border?: object }).border);
/** Conjunto pequeno de círculos + ícone (círculo amarelo deslocado atrás do branco com contorno): uma imagem só. */
const smallRoundArt = (n: LayoutNode): boolean =>
  n.k === 'box' && !hasText(n) && n.box.w <= 90 && n.box.h <= 90 && n.kids.length > 0 && everyNode(n).some((k) => k !== n && roundish(k));

/** Só as folhas e caixas pintadas — a geometria do conteúdo, atravessando tudo. */
const allParagraphs = (items: OutIR[]): PIR[] =>
  items.flatMap((item) => (item.kind === 'p' ? [item] : item.rows.flatMap((r) => r.cells.flatMap((c) => allParagraphs(c.children)))));

const isEmptyP = (k: OutIR) => k.kind === 'p' && !k.runs.length && !k.numbering && !k.bookmark && !k.borderBottom && !k.borderTop && !k.borderLeft;
const painted = (c: CellIR) => Boolean(c.fill || c.backdrop || c.borders);
const filler = (width: number): CellIR => ({ width, children: [] });

/**
 * Encosta `w` px de espaço vazio num lado da linha: alarga a célula da ponta
 * se ela não tem pintura, senão célula vazia (com a cor de fora, `fill`).
 */
const padRow = (cells: CellIR[], w: number, side: 'left' | 'right', fill?: string) => {
  if (w < 0.5) return;
  const edge = side === 'left' ? cells[0] : cells[cells.length - 1];
  // Poucos px: uma célula-fiapo sem cor deixava um recorte branco no canto
  // do card — ela leva a cor da ponta como reserva (`notch`), e a caixa de
  // fora, se tiver cor, pinta por cima (a moldura azul em volta do miolo
  // branco). Ponta com borda: alarga a própria célula (a borda segue inteira).
  if (edge && !edge.vmerge && !keepsRound(edge) && painted(edge) && w < 6 && !edge.borders?.[side] && edge.fill) {
    const notch: CellIR = { width: w, notch: edge.fill, fill: fill && fill !== edge.fill ? fill : undefined, children: [] };
    if (side === 'left') cells.unshift(notch);
    else cells.push(notch);
    return;
  }
  if (edge && !edge.vmerge && (!painted(edge) || w < 6)) {
    const m = edge.margins ?? [0, 0, 0, 0];
    m[side === 'left' ? 3 : 1] += w;
    edge.margins = m;
    edge.width += w;
  } else if (side === 'left') cells.unshift(filler(w));
  else cells.push(filler(w));
};

/**
 * Tabela dentro de tabela vira uma grade só (padrão da equipe: uma célula por
 * elemento, mesclando colunas/linhas). Linha única cujas células guardam cada
 * uma UMA tabela com o mesmo número de linhas (cards lado a lado, cabeçalho +
 * corpo): as linhas de dentro viram linhas da tabela de fora; célula sem
 * tabela (a seta entre os cards) atravessa as linhas mesclada.
 */
const flattenGrid = (t: TIR): TIR => {
  if (t.rows.length !== 1) return t;
  const outer = t.rows[0];
  const nestedOf = (c: CellIR): TIR | null => {
    const real = c.children.filter((k) => !(k.kind === 'p' && (k.spacer !== undefined ? k.spacer < 1 : isEmptyP(k))));
    // Tabela deslocada pra baixo dentro da célula (espaçador antes) perderia o deslocamento.
    const lead = c.children[0];
    if (lead?.kind === 'p' && lead.spacer !== undefined && lead.spacer >= 1) return null;
    if (real.length !== 1 || real[0].kind !== 't' || (painted(c) && !edgeOnly(c)) || c.vmerge) return null;
    return real[0];
  };
  // Célula só com linha em cima/embaixo (o fio de 1px no pé da linha do
  // tempo): achata igual, e a linha passa pras células da ponta de dentro.
  const edgeOnly = (c: CellIR) => !c.fill && !c.backdrop && !c.round && !c.notch && !c.borders?.left && !c.borders?.right;
  const nested = outer.cells.map(nestedOf);
  const n = nested.find(Boolean)?.rows.length;
  if (!n || nested.some((x) => x && x.rows.length !== n)) return t;
  // Só quando a tabela de dentro ocupa a célula toda na altura (cabeçalho +
  // corpo do card); um selo pequeno no topo da célula esticaria até o pé.
  const tall = (x: TIR) => x.rows.reduce((a, r) => a + (r.height ?? 0), 0);
  // Card com várias linhas (cabeçalho + corpo) pode ser um pouco mais baixo que o vizinho.
  if (!outer.height || nested.some((x) => x && tall(x) < outer.height! * (n > 1 ? 0.8 : 1) - 2)) return t;
  const rows = Array.from({ length: n }, (_, r): TIRRow => ({
    height: Math.max(0, ...nested.map((x) => x?.rows[r].height ?? 0)) || undefined,
    fit: outer.fit && nested.every((x) => !x || x.rows[r].fit),
    cells: [] as CellIR[],
  }));
  // A última linha completa a altura da linha de fora (coluna mais alta que a soma das de dentro).
  const inner = rows.slice(0, -1).reduce((a, r) => a + (r.height ?? 0), 0);
  if (outer.height) rows[n - 1].height = Math.max(rows[n - 1].height ?? 0, outer.height - inner);
  outer.cells.forEach((c, i) => {
    const x = nested[i];
    if (!x) {
      // Mesclada na vertical: o Word desenha borda e fundo por pedaço — cada
      // pedaço leva o fundo e as laterais; o de cima a borda de cima, o
      // último a de baixo (senão o card ficava sem borda embaixo e do lado).
      const b = c.borders ?? {};
      const part = (r: number): CellIR['borders'] =>
        c.borders ? { left: b.left, right: b.right, ...(r === 0 ? { top: b.top } : {}), ...(r === n - 1 ? { bottom: b.bottom } : {}) } : undefined;
      rows.forEach((row, r) =>
        row.cells.push(
          r === 0
            ? { ...c, borders: part(0), vmerge: n > 1 ? 'restart' : undefined }
            : { width: c.width, margins: c.margins, fill: c.fill, borders: part(r), vmerge: 'continue', children: [] },
        ),
      );
      return;
    }
    const left = (c.margins?.[3] ?? 0) + x.indent;
    const right = c.width - left - x.width;
    x.rows.forEach((xr, r) => {
      const cells = xr.cells.map((k) => ({ ...k, margins: k.margins ? [...k.margins] as CellIR['margins'] : undefined }));
      padRow(cells, left, 'left', c.fill);
      padRow(cells, right, 'right', c.fill);
      for (const side of ['top', 'bottom'] as const) {
        const line = c.borders?.[side];
        if (line && r === (side === 'top' ? 0 : x.rows.length - 1)) for (const k of cells) if (!k.borders?.[side]) k.borders = { ...k.borders, [side]: line };
      }
      rows[r].cells.push(...cells);
    });
  });
  return { ...t, rows };
};

/**
 * Tabela de uma célula que só embrulha outra tabela (a caixa do item com a
 * linha embaixo, em volta de "ícone | texto"): some a de fora — fundo,
 * bordas e margens passam pra de dentro. Uma tabela por estrutura, sem
 * linhas fantasma em cima nem tabela dentro de tabela.
 */
const unwrap = (t: TIR): TIR => {
  if (t.rows.length !== 1 || t.rows[0].cells.length !== 1) return t;
  const outer = t.rows[0].cells[0];
  // Card arredondado fica inteiro: a forma guarda a célula com o conteúdo dentro.
  if (outer.backdrop || outer.vmerge || keepsRound(outer)) return t;
  const real = outer.children.filter((k) => !(k.kind === 'p' && (k.spacer !== undefined || isEmptyP(k)) && !k.bookmark));
  if (real.length !== 1 || real[0].kind !== 't') return t;
  const inner = real[0];
  // Espaços antes/depois da tabela de dentro viram margem de cima/baixo.
  const at = outer.children.indexOf(inner);
  const gapOf = (ks: OutIR[]) => ks.reduce((a, k) => a + (k.kind === 'p' && k.spacer !== undefined ? k.spacer : 0), 0);
  const [mt0, , mb0, ml] = outer.margins ?? [0, 0, 0, 0];
  const mt = mt0 + gapOf(outer.children.slice(0, at));
  let mb = mb0 + gapOf(outer.children.slice(at + 1));
  // Sobra fina embaixo de um miolo de outra cor (o branco dentro do card
  // azul, 4px antes da borda): vira linha da cor de fora — esticar o miolo
  // apagava a moldura de baixo. Sobra grande é só espaço (o fim do slide):
  // fica na última linha, que cresce se o Word desenhar mais alto.
  const lastIn = inner.rows[inner.rows.length - 1];
  const tail = (t.rows[0].height ?? 0) - mt - mb - inner.rows.reduce((a, r) => a + (r.height ?? 0), 0);
  if (tail >= 1 && tail <= 16 && outer.fill && inner.rows.length > 1 && lastIn.cells.some((c) => c.fill && c.fill !== outer.fill)) mb += tail;
  const b = outer.borders ?? {};
  const rows = inner.rows.map((r, ri) => {
    const cells = r.cells.map((c) => ({ ...c, margins: c.margins ? ([...c.margins] as CellIR['margins']) : undefined, fill: c.fill ?? outer.fill }));
    padRow(cells, ml + inner.indent, 'left', outer.fill);
    padRow(cells, outer.width - ml - inner.indent - inner.width, 'right', outer.fill);
    for (const c of cells) if (!c.fill && outer.fill) c.fill = outer.fill;
    const first = ri === 0;
    const last = ri === inner.rows.length - 1;
    cells.forEach((c, ci) => {
      const m = c.margins ?? [0, 0, 0, 0];
      c.margins = [m[0] + (first ? mt : 0), m[1], m[2] + (last ? mb : 0), m[3]];
      // A arte fica ancorada no topo da célula: acompanha a margem nova.
      if (first && c.backdrop && mt) c.backdrop = { ...c.backdrop, y: (c.backdrop.y ?? 0) + mt };
      c.borders = {
        ...c.borders,
        ...(first && b.top ? { top: b.top } : {}),
        ...(last && b.bottom ? { bottom: b.bottom } : {}),
        ...(ci === 0 && b.left ? { left: b.left } : {}),
        ...(ci === cells.length - 1 && b.right ? { right: b.right } : {}),
      };
    });
    return { ...r, cells, fit: r.fit && t.rows[0].fit };
  });
  // Grade de várias linhas (composição do Figma): o espaço interno da caixa
  // de fora vira uma linha vazia em cima e outra embaixo — somado à primeira
  // linha, esticava junto as peças mescladas dela (os quadrados da "soma").
  const padRowOf = (h: number, side: 'top' | 'bottom'): TIRRow => ({
    height: h,
    exact: true,
    cells: [{ width: outer.width, fill: outer.fill, borders: { left: b.left, right: b.right, ...(side === 'top' ? { top: b.top } : { bottom: b.bottom }) }, children: [] }],
  });
  if (inner.rows.length > 1 && (mt >= 1 || mb >= 1)) {
    for (const [ri, r] of rows.entries()) {
      for (const c of r.cells) {
        if (ri === 0 && c.borders) delete c.borders.top;
        if (ri === rows.length - 1 && c.borders) delete c.borders.bottom;
        if (c.margins) c.margins = [c.margins[0] - (ri === 0 ? mt : 0), c.margins[1], c.margins[2] - (ri === rows.length - 1 ? mb : 0), c.margins[3]];
        if (c.backdrop && ri === 0 && mt) c.backdrop = { ...c.backdrop, y: (c.backdrop.y ?? 0) - mt };
      }
    }
    return { ...t, rows: [...(mt >= 1 ? [padRowOf(mt, 'top')] : []), ...rows, ...(mb >= 1 ? [padRowOf(mb, 'bottom')] : [])] };
  }
  // A altura de cada linha inclui o espaço de cima/baixo que veio da caixa de
  // fora (vira espaçamento de parágrafo): sem isso a soma das linhas ficava
  // menor que a real e quem completa a altura (flattenGrid) esticava demais.
  if (rows[0].height !== undefined) rows[0].height += mt;
  const lastRow = rows[rows.length - 1];
  if (lastRow.height !== undefined) lastRow.height += mb;
  const innerH = rows.reduce((a, r) => a + (r.height ?? 0), 0);
  const outerH = t.rows[0].height ?? 0;
  if (outerH > innerH) lastRow.height = (lastRow.height ?? 0) + (outerH - innerH);
  return { ...t, rows };
};

/**
 * Célula cujo conteúdo é só uma tabela de uma linha (card colorido com
 * "selo | texto" dentro, ao lado de um ícone): as células de dentro entram
 * na própria linha de fora, herdando fundo, bordas e margens.
 */
const inlineCells = (t: TIR): TIR => {
  const rows = t.rows.map((row) => {
    const cells: CellIR[] = [];
    // Tabela de dentro que entra na linha: a altura dela (se fixa) passa a ser a da linha.
    let fit = row.fit;
    for (const c of row.cells) {
      const real = c.children.filter((k) => !(k.kind === 'p' && (k.spacer !== undefined || isEmptyP(k)) && !k.bookmark));
      const inner = real.length === 1 && real[0].kind === 't' && real[0].rows.length === 1 ? real[0] : null;
      // Tabelinha pintada mais baixa que a linha (etiqueta branca de 30px ao
      // lado de um título de 59px): fica aninhada, do tamanho dela — a cor
      // passada pra célula de fora pintava a linha inteira.
      const tall = (x: TIR) => {
        if (!x.rows[0].cells.some(painted)) return true;
        const gaps = c.children.reduce((a, k) => a + (k.kind === 'p' && k.spacer !== undefined ? k.spacer : 0), 0);
        const own = (c.margins?.[0] ?? 0) + (c.margins?.[2] ?? 0) + gaps;
        return !row.height || !x.rows[0].height || Math.abs(row.height - own - x.rows[0].height) <= 2;
      };
      if (inner && !tall(inner)) {
        cells.push(c);
        continue;
      }
      // Pintada e bem mais estreita que a célula (a etiqueta): não passa a cor pra célula toda.
      const wide = (x: TIR) => !x.rows[0].cells.some(painted) || x.width >= 0.9 * (c.width - (c.margins?.[1] ?? 0) - (c.margins?.[3] ?? 0));
      // Tabelinha 1×1 (a bola da seta na coluna do meio, mesclada): o conteúdo
      // e a arte passam pra própria célula.
      if (inner && inner.rows[0].cells.length === 1 && !painted(c) && !inner.rows[0].cells[0].vmerge && wide(inner)) {
        const ic = inner.rows[0].cells[0];
        const at = c.children.indexOf(inner);
        const before = c.children.slice(0, at).reduce((a, k) => a + (k.kind === 'p' && k.spacer !== undefined ? k.spacer : 0), 0);
        const dx = inner.indent;
        cells.push({
          ...c,
          fill: ic.fill,
          borders: ic.borders,
          round: ic.round,
          backdrop: ic.backdrop ? { ...ic.backdrop, x: (ic.backdrop.x ?? 0) + dx, y: (ic.backdrop.y ?? 0) + before } : undefined,
          children: [...c.children.slice(0, at), ...ic.children, ...c.children.slice(at + 1)],
        });
        fit = fit && inner.rows[0].fit;
        continue;
      }
      if (!inner || c.backdrop || c.vmerge || keepsRound(c) || inner.rows[0].cells.some((k) => k.vmerge)) {
        cells.push(c);
        continue;
      }
      const at = c.children.indexOf(inner);
      const gapOf = (ks: OutIR[]) => ks.reduce((a, k) => a + (k.kind === 'p' && k.spacer !== undefined ? k.spacer : 0), 0);
      const [mt0, , mb0, ml] = c.margins ?? [0, 0, 0, 0];
      const mt = mt0 + gapOf(c.children.slice(0, at));
      const mb = mb0 + gapOf(c.children.slice(at + 1));
      const b = c.borders ?? {};
      const got = inner.rows[0].cells.map((k) => ({ ...k, margins: k.margins ? ([...k.margins] as CellIR['margins']) : undefined, fill: k.fill ?? c.fill }));
      padRow(got, ml + inner.indent, 'left', c.fill);
      padRow(got, c.width - ml - inner.indent - inner.width, 'right', c.fill);
      got.forEach((k, ki) => {
        if (!k.fill && c.fill) k.fill = c.fill;
        const m = k.margins ?? [0, 0, 0, 0];
        k.margins = [m[0] + mt, m[1], m[2] + mb, m[3]];
        if (k.backdrop && mt) k.backdrop = { ...k.backdrop, y: (k.backdrop.y ?? 0) + mt };
        // Linha de dentro centralizada na célula de fora (barra "VOCÊ ESTÁ EM |
        // Apresentação" no meio da faixa do "Voltar ao menu"): subindo as
        // células, o centro vale pra elas — no topo, o texto grudava em cima.
        k.vAlign = c.vAlign === 'center' && (k.vAlign ?? 'top') === 'top' ? 'center' : k.vAlign ?? c.vAlign;
        k.borders = {
          ...k.borders,
          ...(b.top ? { top: b.top } : {}),
          ...(b.bottom ? { bottom: b.bottom } : {}),
          ...(ki === 0 && b.left ? { left: b.left } : {}),
          ...(ki === got.length - 1 && b.right ? { right: b.right } : {}),
        };
      });
      cells.push(...got);
      fit = fit && inner.rows[0].fit;
    }
    return { ...row, cells, fit };
  });
  return { ...t, rows };
};

/** Mesma faixa horizontal (uma dentro da outra ou quase): dá pra ser uma tabela só. */
const canJoin = (a: TIR, b: TIR) => Math.min(a.indent + a.width, b.indent + b.width) - Math.max(a.indent, b.indent) > 0.5 * Math.min(a.width, b.width);

/** Junta `b` embaixo de `a`: as duas passam a cobrir a mesma faixa (células vazias/alargadas nas pontas). */
const join = (a: TIR, b: TIR) => {
  const L = Math.min(a.indent, b.indent);
  const R = Math.max(a.indent + a.width, b.indent + b.width);
  for (const t of [a, b]) {
    for (const row of t.rows) {
      padRow(row.cells, t.indent - L, 'left');
      padRow(row.cells, R - (t.indent + t.width), 'right');
    }
    t.indent = L;
    t.width = R - L;
  }
  a.rows.push(...b.rows);
};

/**
 * Vão entre duas estruturas vira espaço dentro da tabela: no fim da linha de
 * cima se ela não tem fundo nem linha embaixo, no começo da de baixo se ela
 * não tem fundo nem linha em cima; senão, uma linha vazia só pro vão.
 */
const absorb = (a: TIR, b: TIR, gap: number): boolean => {
  const last = a.rows[a.rows.length - 1];
  const first = b.rows[0];
  const clear = (row: TIR['rows'][number], side: 'top' | 'bottom') => row.cells.every((c) => !c.fill && !c.backdrop && !c.borders?.[side]);
  if (clear(last, 'bottom')) {
    for (const c of last.cells) c.children = [...c.children, spacer(gap)];
    if (last.height) last.height += gap;
  } else if (clear(first, 'top')) {
    for (const c of first.cells) c.children = [spacer(gap), ...c.children];
    if (first.height) first.height += gap;
  } else {
    b.rows.unshift({ height: gap, cells: [{ width: b.width, children: [spacer(gap)] }] });
  }
  return true;
};

/**
 * Estruturas empilhadas na mesma faixa viram UMA tabela, uma linha cada
 * (padrão da equipe: "mesma estrutura visual em uma mesma tabela") — coladas
 * ou com um vão que cabe numa linha sem pintura. Some também o parágrafo
 * mínimo que o Word exige entre duas tabelas.
 */
/**
 * Primeira linha da tabela que é só um texto de ponta a ponta, sem fundo nem
 * borda ("OBRIGAÇÕES DA CONTRATADA" em cima do quadro): sai da tabela como
 * texto normal na página.
 */
const liftTitle = (t: TIR): OutIR[] => {
  if (t.rows.length < 2) return [t];
  const first = t.rows[0];
  const content = first.cells.filter((c) => c.children.some((k) => !(k.kind === 'p' && isEmptyP(k))));
  if (content.length !== 1 || first.cells.some(painted) || first.cells.some((c) => c.vmerge)) return [t];
  const c = content[0];
  if (!c.children.every((k) => k.kind === 'p')) return [t];
  const offset = t.indent + first.cells.slice(0, first.cells.indexOf(c)).reduce((a, x) => a + x.width, 0) + (c.margins?.[3] ?? 0);
  const ps = (c.children as PIR[]).map((p) => ({ ...p, indentLeft: (p.indentLeft ?? 0) + offset, tabs: p.tabs?.map((x) => x + offset) }));
  return [...ps, { ...t, rows: t.rows.slice(1) }];
};

/**
 * Título de tópico montado em linha — ícone pequeno, número, título em letra
 * maior, sem fundo nem borda ("▸ 3 O conceito…"): um parágrafo só, com
 * tabulação nas posições do Studio e recuo deslocado (o título que quebra
 * alinha no começo dele). Era uma tabela de três células dentro do card
 * (time de projetos, dez/2026: "tabelas dentro de tabelas").
 */
const inlineRow = (t: TIR, nested: boolean): OutIR => {
  if (t.rows.length !== 1 || t.rows[0].cells.length < 2) return t;
  const cells = t.rows[0].cells;
  if (cells.some((c) => painted(c) || c.round || c.vmerge || c.notch)) return t;
  const parts: { p: PIR; x: number; before: number; after: number }[] = [];
  let x = t.indent;
  for (const c of cells) {
    const isGap = (k: OutIR): boolean => loneSpacer(k);
    const content = c.children.filter((k) => !isGap(k));
    const k = content[0];
    if (content.length > 1 || (k && k.kind !== 'p')) return t;
    const p = k?.kind === 'p' ? k : undefined;
    if (p) {
      if (p.numbering || p.bookmark || p.borderLeft || p.borderTop || p.borderBottom || p.back || p.marker || p.frozen || p.blank || !p.runs.length) return t;
      if (p.align && p.align !== 'left') return t;
      const at = c.children.indexOf(p);
      const gaps = (ks: OutIR[]) => ks.reduce((a, k) => a + (k as PIR).spacer!, 0);
      parts.push({ p, x: x + (c.margins?.[3] ?? 0) + (p.indentLeft ?? 0), before: (c.margins?.[0] ?? 0) + gaps(c.children.slice(0, at)), after: (c.margins?.[2] ?? 0) + gaps(c.children.slice(at + 1)) });
    }
    x += c.width;
  }
  const image = (p: PIR) => p.runs.every((r) => r.kind === 'img' && r.w <= 24 && r.h <= 24);
  const size = (p: PIR) => Math.max(0, ...p.runs.map((r) => (r.kind === 'text' ? r.run.size : 0)));
  const last = parts[parts.length - 1];
  const chars = (p: PIR) => p.runs.reduce((a, r) => a + (r.kind === 'text' ? r.text.trim().length : 0), 0);
  // Item de menu dentro de um card ("01 | Para que serve…"): número curto e
  // o título ao lado. Só aninhado — as linhas do Sumário no corpo continuam
  // tabela (padrão da equipe).
  const numbered = nested && parts.length === 2 && !image(parts[0].p) && parts[0].p.single && chars(parts[0].p) <= 3 && chars(last.p) > 3 && !image(last.p);
  if (!numbered) {
    if (parts.length < 2 || parts.length > 3 || !image(parts[0].p) || image(last.p)) return t;
    // Só o último pode quebrar linha; os outros cabem numa (número, ícone).
    if (parts.slice(1, -1).some((q) => !q.p.single || image(q.p))) return t;
    // Título: a letra maior da linha é a do último e passa do corpo.
    if (size(last.p) < 1.2 * (bodyHalf / 1.5) || parts.slice(1, -1).some((q) => size(q.p) > size(last.p))) return t;
  }
  const runs: RunIR[] = parts.flatMap((q, i) => (i ? [{ kind: 'tab' } as RunIR, ...q.p.runs] : q.p.runs));
  return {
    ...last.p,
    runs,
    indentLeft: last.x,
    hanging: last.x - parts[0].x,
    tabs: parts.slice(1).map((q) => q.x),
    indentRight: (last.p.indentRight ?? 0) + (cells[cells.length - 1].margins?.[1] ?? 0),
    spaceBefore: last.before + (last.p.spaceBefore ?? 0),
    spaceAfter: last.after + (last.p.spaceAfter ?? 0),
    single: undefined,
  };
};

const mergeTables = (items: OutIR[], nested = false): OutIR[] => {
  const out: OutIR[] = [];
  for (let item of items) {
    if (item.kind === 't') {
      item.rows.forEach((r) => r.cells.forEach((c) => (c.children = mergeTables(c.children, true))));
      const row: OutIR = inlineRow(inlineCells(unwrap(flattenGrid(unwrap(item)))), nested);
      if (row.kind === 'p') {
        out.push(row);
        continue;
      }
      item = row;
    }
    const prev = out[out.length - 1];
    const prev2 = out[out.length - 2];
    if (item.kind === 't' && prev?.kind === 't' && canJoin(prev, item)) {
      join(prev, item);
      continue;
    }
    if (item.kind === 't' && prev?.kind === 'p' && prev.spacer !== undefined && !prev.bookmark && prev2?.kind === 't' && canJoin(prev2, item) && absorb(prev2, item, prev.spacer)) {
      out.pop();
      join(prev2, item);
      continue;
    }
    out.push(item);
  }
  return out.flatMap((k) => (k.kind === 't' ? liftTitle(k) : [k]));
};

const everyNode = (n: LayoutNode): LayoutNode[] => [n, ...(n.k === 'box' ? n.kids.flatMap(everyNode) : [])];
/** Imagens soltas: a própria imagem ou alguma caixa em volta dela tem posição absoluta. */
const looseImages = (n: LayoutNode, inAbs = false): LayoutNode[] =>
  n.k === 'img' || n.k === 'raster' ? (inAbs || n.abs ? [n] : []) : n.k === 'box' ? n.kids.flatMap((k) => looseImages(k, inAbs || Boolean(n.abs))) : [];

/** Cópia da árvore sem os nós dados. */
const without = (n: LayoutNode, drop: Set<LayoutNode>): LayoutNode =>
  n.k === 'box'
    ? {
        ...n,
        kids: n.kids
          .filter((k) => !drop.has(k))
          .map((k) => without(k, drop))
          // Caixa que ficou vazia (só embrulhava o que saiu) some junto.
          .filter((k) => k.k !== 'box' || k.kids.length || decorated(k) || k.bgImage),
      }
    : n;

const rgb = (hex: string) => [0, 2, 4].map((i) => parseInt(hex.slice(i, i + 2), 16));
// Só arredondamento de cor: cinza bem claro (f5f5f5 no branco) é card de verdade.
const near = (a: string, b: string) => rgb(a).every((v, i) => Math.abs(v - rgb(b)[i]) <= 3);

/**
 * Cópia da árvore sem fundo da mesma cor da página embaixo (branco em página
 * branca, azul no Quadro resumo azul): não se vê — e viraria tabela à toa
 * (a equipe quer título como texto na página).
 */
const stripSame = (n: LayoutNode, page: string): LayoutNode => {
  if (n.k !== 'box' && n.k !== 'text' && n.k !== 'shape') return n;
  const fill = (n as { fill?: string }).fill;
  // Só o preenchimento sai (a borda fica): fundo da cor da página não se vê, e
  // sombreamento de célula cobre a arte atrás do texto (a linha do tempo
  // dentro de um quadro branco com borda sumia).
  const plain = fill && near(fill, page) && !(n as { paint?: boolean }).paint;
  const copy = plain ? { ...n, fill: undefined } : { ...n };
  // Dentro de uma caixa pintada o que está embaixo já não é a página: o selo
  // branco em cima do card colorido continua branco.
  if (copy.k !== 'box') return copy;
  return fill && !plain ? copy : { ...copy, kids: copy.kids.map((k) => stripSame(k, page)) };
};

/**
 * Conteúdo que passa da largura disponível (caixa larga dentro de uma coluna
 * estreitada): a tabela encolhe na célula mais larga — o Word corta o que
 * passa da célula, não quebra.
 */
const fit = (items: OutIR[], width: number): void => {
  for (const item of items) {
    if (item.kind !== 't') continue;
    const over = item.indent + item.width - width;
    if (over > 0.5) {
      const shift = Math.min(item.indent, over);
      item.indent -= shift;
      const cut = over - shift;
      if (cut > 0.5) {
        for (const row of item.rows) {
          const widest = row.cells.reduce((a, c) => (c.width > a.width ? c : a));
          widest.width = Math.max(1, widest.width - cut);
        }
        item.width -= cut;
      }
    }
    for (const row of item.rows) for (const c of row.cells) fit(c.children, c.width - (c.margins ? c.margins[1] + c.margins[3] : 0));
  }
};

/**
 * Entre duas tabelas do corpo, o espaço é uma linha em branco de verdade
 * (estilo Normal, cresce quando alguém digita e empura a tabela de baixo).
 * Espaçador de altura fixa ali fazia o texto digitado sumir atrás da tabela.
 */
/**
 * Estruturas coladas no Studio (vão de até 4px — as linhas do Sumário, cada
 * uma um bloco): uma tabela só, uma linha cada. Só entre estruturas com
 * espaço visível fica a linha em branco digitável (separate).
 */
/** Parágrafo que pode levar o vão como espaço antes/depois (texto ou imagem, sem borda nem âncora). */
const takesGap = (k: OutIR | undefined): k is PIR =>
  k?.kind === 'p' && k.spacer === undefined && !k.blank && !k.frozen && !k.back && !k.marker && (k.runs.length > 0 || Boolean(k.numbering)) && !k.borderLeft && !k.borderTop && !k.borderBottom;
const loneSpacer = (k: OutIR | undefined): k is PIR => k?.kind === 'p' && k.spacer !== undefined && !k.runs.length && !k.bookmark && !k.pageBreakBefore && !k.frozen;

/**
 * Tabelinha de uma célula só com texto e uma linha embaixo, da largura toda
 * ("Guarde esse ponto" com o fio embaixo, dentro do card): o texto sai como
 * parágrafo com borda inferior, o padding vira o vão até a linha. Era tabela
 * dentro de tabela (time de projetos, dez/2026).
 */
const ruledText = (items: OutIR[], width: number): OutIR[] =>
  items.flatMap((k): OutIR[] => {
    if (k.kind !== 't' || k.rows.length !== 1 || k.rows[0].cells.length !== 1) return [k];
    const c = k.rows[0].cells[0];
    const b = c.borders;
    if (c.fill || c.backdrop || c.round || c.notch || c.vmerge || !b?.bottom || b.top || b.left || b.right) return [k];
    const [mt, mr, mb, ml] = c.margins ?? [0, 0, 0, 0];
    if (Math.abs(k.indent) > 2 || Math.abs(k.width - width) > 4 || mr > 2 || ml > 2) return [k];
    if (!c.children.every((x) => x.kind === 'p' && !x.borderBottom && !x.borderTop && !x.borderLeft && !x.back && !x.marker && !x.frozen)) return [k];
    const ps = (c.children as PIR[]).map((p) => ({ ...p, indentLeft: (p.indentLeft ?? 0) + k.indent + ml, indentRight: (p.indentRight ?? 0) + mr, tabs: p.tabs?.map((x) => x + k.indent + ml) }));
    let top = mt;
    while (ps.length && loneSpacer(ps[0])) top += ps.shift()!.spacer!;
    let under = mb;
    while (ps.length && loneSpacer(ps[ps.length - 1])) under += ps.pop()!.spacer!;
    const first = ps[0];
    const last = ps[ps.length - 1];
    if (!first || !takesGap(first) || !takesGap(last) || under > 40) return [k];
    first.spaceBefore = (first.spaceBefore ?? 0) + top;
    last.borderBottom = { ...b.bottom, space: under + (last.spaceAfter ?? 0) };
    last.spaceAfter = 0;
    return ps;
  });

/**
 * Quadro pintado só com um parágrafo de texto, dentro de um card de outra
 * cor ("O que acontece: …" branco no card cinza): parágrafo com
 * sombreamento e borda nos quatro lados — a borda da cor do quadro (ou a do
 * Studio) com o padding como vão até o texto. Era tabela dentro de tabela.
 */
const boxedText = (items: OutIR[], width: number, under?: string): OutIR[] =>
  items.flatMap((k): OutIR[] => {
    if (k.kind !== 't' || k.rows.length !== 1 || k.rows[0].cells.length !== 1) return [k];
    const c = k.rows[0].cells[0];
    if (!c.fill || c.fill === under || c.backdrop || c.round || c.notch || c.vmerge) return [k];
    const sides = c.borders ? (['top', 'right', 'bottom', 'left'] as const).map((s) => c.borders![s]) : [];
    const line = sides[0];
    if (c.borders && !(line && sides.every((x) => x && x.w === line.w && x.color === line.color && x.style === line.style))) return [k];
    const isGap = (x: OutIR): boolean => loneSpacer(x);
    const ps = c.children.filter((x) => !isGap(x));
    const p = ps[0];
    if (ps.length !== 1 || p.kind !== 'p' || !takesGap(p) || p.numbering || p.shade || (p.align && p.align !== 'left' && p.align !== 'both')) return [k];
    const at = c.children.indexOf(p);
    const gaps = (xs: OutIR[]) => xs.reduce((a, x) => a + ((x as PIR).spacer ?? 0), 0);
    const [mt, mr, mb, ml] = c.margins ?? [0, 0, 0, 0];
    const pad: [number, number, number, number] = [mt + gaps(c.children.slice(0, at)) + (p.spaceBefore ?? 0), mr, mb + gaps(c.children.slice(at + 1)) + (p.spaceAfter ?? 0), ml];
    if (pad.some((x) => x > 41) || k.indent < -0.5 || k.indent + k.width > width + 4) return [k];
    const bw = line ? line.w : 0.5;
    return [
      {
        ...p,
        shade: c.fill,
        box: { pad, line: line ?? { w: 0.5, color: c.fill } },
        indentLeft: k.indent + bw + ml + (p.indentLeft ?? 0),
        tabs: p.tabs?.map((x) => x + k.indent + bw + ml),
        indentRight: Math.max(0, width - k.indent - k.width) + bw + mr + (p.indentRight ?? 0),
        spaceBefore: 0,
        spaceAfter: 0,
      },
    ];
  });

/** Espaçadores de célula encostados num parágrafo de texto viram espaço antes (do de baixo) ou depois (do de cima). */
const foldSpacers = (items: OutIR[]): OutIR[] => {
  const out: OutIR[] = items.map((k) => (k.kind === 'p' ? { ...k } : k));
  for (let i = 0; i < out.length; i++) {
    const k = out[i];
    if (!loneSpacer(k)) continue;
    const next = out[i + 1];
    const prev = out[i - 1];
    // Linha só embaixo (título com fio): o espaço antes fica acima do texto, a linha não mexe.
    const ruled = next?.kind === 'p' && next.borderBottom && takesGap({ ...next, borderBottom: undefined });
    if (takesGap(next) || ruled) (next as PIR).spaceBefore = ((next as PIR).spaceBefore ?? 0) + k.spacer!;
    else if (takesGap(prev)) prev.spaceAfter = (prev.spaceAfter ?? 0) + k.spacer!;
    else continue;
    out.splice(i--, 1);
  }
  // Célula só de vãos (coluna de enchimento): um espaçador só, da soma.
  if (out.length > 1 && out.every(loneSpacer)) return [spacer(out.reduce((a, k) => a + (k as PIR).spacer!, 0))];
  return out;
};

/**
 * Mesma grade de colunas (a última linha de `a` e as de `b`), sem nada que a
 * junção estrague: mesclas, arte ancorada, card arredondado, linha já
 * desenhada embaixo de `a`. Divisa entre duas células sem pintura que caiu
 * noutro lugar (o vão entre o título e a descrição ficou na margem direita de
 * uma e na esquerda da outra, conforme o texto quebra ou não) é acertada: o
 * vão passa de uma margem pra outra e o texto fica onde estava.
 */
const sameGrid = (a: TIR, b: TIR) => {
  const last = a.rows[a.rows.length - 1];
  const near2 = (x: number, y: number) => Math.abs(x - y) <= 2;
  const fixed = (c: CellIR) => !c.vmerge && !c.backdrop && !c.round;
  if (!near2(a.indent, b.indent) || !near2(a.width, b.width) || !last.cells.every((c) => fixed(c) && !c.borders?.bottom)) return false;
  const moves: (() => void)[] = [];
  for (const r of b.rows) {
    if (r.cells.length !== last.cells.length || !r.cells.every(fixed)) return false;
    let edgeA = 0;
    let edgeB = 0;
    // Larguras já com os acertos das divisas anteriores.
    const widths = r.cells.map((c) => c.width);
    for (let i = 0; i < r.cells.length - 1; i++) {
      edgeA += last.cells[i].width;
      edgeB += widths[i];
      const d = edgeA - edgeB;
      if (Math.abs(d) <= 2) continue;
      const [l, rt] = [r.cells[i], r.cells[i + 1]];
      if (painted(l) || painted(rt) || painted(last.cells[i]) || painted(last.cells[i + 1])) return false;
      // Quem cede o espaço tem que ter essa folga de margem.
      const giver = d < 0 ? (l.margins?.[1] ?? 0) : (rt.margins?.[3] ?? 0);
      if (giver < Math.abs(d) - 0.5) return false;
      moves.push(() => {
        const ml: [number, number, number, number] = [...(l.margins ?? [0, 0, 0, 0])];
        const mr: [number, number, number, number] = [...(rt.margins ?? [0, 0, 0, 0])];
        ml[1] = Math.max(0, ml[1] + d);
        mr[3] = Math.max(0, mr[3] - d);
        l.margins = ml;
        rt.margins = mr;
        l.width += d;
        rt.width -= d;
      });
      widths[i] += d;
      widths[i + 1] -= d;
      edgeB += d;
    }
  }
  moves.forEach((m) => m());
  return true;
};

const joinTight = (items: OutIR[]): OutIR[] => {
  const out: OutIR[] = [];
  for (const item of items) {
    const prev = out[out.length - 1];
    const prev2 = out[out.length - 2];
    if (item.kind === 't' && prev?.kind === 't' && canJoin(prev, item)) {
      join(prev, item);
      continue;
    }
    const tiny = prev?.kind === 'p' && prev.spacer !== undefined && prev.spacer <= 4 && !prev.bookmark && !prev.pageBreakBefore && !prev.runs.length;
    if (item.kind === 't' && tiny && prev2?.kind === 't' && canJoin(prev2, item) && absorb(prev2, item, (prev as PIR).spacer!)) {
      out.pop();
      join(prev2, item);
      continue;
    }
    // Linhas da mesma estrutura com um vão pequeno entre elas (a "Ficha
    // rápida" e a lista de entregas da IA: um bloco por linha, 6px entre
    // eles): UMA tabela, o vão vira linha da cor da página embaixo de cada
    // linha. Separadas, cada linha era uma tabela com um parágrafo no meio
    // (time de projetos, dez/2026: "criação de tabelas quebrada").
    const gapLine = prev?.kind === 'p' && prev.under && prev.spacer !== undefined && prev.spacer <= 12 && !prev.bookmark && !prev.pageBreakBefore && !prev.runs.length;
    const topLine = item.kind === 't' && item.rows[0].cells.some((c) => c.borders?.top);
    if (item.kind === 't' && gapLine && !topLine && prev2?.kind === 't' && sameGrid(prev2, item)) {
      const gap = (prev as PIR).spacer!;
      const under = (prev as PIR).under!;
      // Página com imagem de fundo: linha branca viraria tarja sobre a arte —
      // o vão fica transparente (linha vazia, como entre as linhas do Sumário).
      if (under === 'art') absorb(prev2, item, gap);
      else for (const c of prev2.rows[prev2.rows.length - 1].cells) c.borders = { ...c.borders, bottom: { w: gap, color: under } };
      out.pop();
      join(prev2, item);
      continue;
    }
    // Entre as linhas, um bloco só com uma imagem (o fio que liga os números
    // da lista): vira uma linha da tabela, com o vão embaixo dele.
    const prev3 = out[out.length - 3];
    const divider = (k: OutIR | undefined): k is PIR =>
      k?.kind === 'p' && k.runs.length > 0 && k.runs.every((r) => r.kind === 'img' && r.h <= 24) && !k.bookmark && !k.numbering && !k.borderBottom && !k.borderTop && !k.borderLeft && !k.pageBreakBefore;
    const after = prev?.kind === 'p' && prev.under && prev.spacer !== undefined && prev.spacer <= 24 && !prev.bookmark && !prev.pageBreakBefore && !prev.runs.length;
    if (item.kind === 't' && after && divider(prev2) && prev3?.kind === 't' && prev2.runs.reduce((a, r) => a + (r.kind === 'img' ? r.w : 0), 0) <= prev3.width && sameGrid(prev3, item)) {
      const p = { ...prev2, spaceAfter: (prev2.spaceAfter ?? 0) + (prev as PIR).spacer!, indentLeft: (prev2.indentLeft ?? 0) - prev3.indent };
      prev3.rows.push({ cells: [{ width: prev3.width, children: [p] }] });
      out.splice(out.length - 2, 2);
      join(prev3, item);
      continue;
    }
    out.push(item);
  }
  return out;
};

const separate = (items: OutIR[]): OutIR[] =>
  items.map((item, i) =>
    item.kind === 'p' && item.spacer !== undefined && item.spacer >= 1 && !item.runs.length && !item.pageBreakBefore && i > 0
      ? growGap(item.spacer, item)
      : item,
  );

/**
 * Vão entre tabelas que cresce: altura "pelo menos" o vão do Studio, com a
 * fonte da marca do tamanho que cabe nele. Quem digita ali (ou aumenta a
 * fonte) empurra a tabela de baixo — altura fixa escondia o texto atrás dela.
 */
const growGap = (gap: number, from: PIR): PIR => {
  // A fonte para em 72pt (~110px de linha): vão maior (capa com o quadro
  // no pé da página) completa com espaço antes, senão o quadro subia.
  const most = (144 / 1.5) * simpleRatio;
  // Capa: o vão é fixo, do tamanho do Studio (ver frozenLine).
  if (from.frozen) return { kind: 'p', runs: [], bookmark: from.bookmark, line: { value: Math.max(MIN_LINE, tw(gap)), rule: 'exact' }, frozen: true };
  return {
    kind: 'p',
    runs: [],
    bookmark: from.bookmark,
    spaceBefore: gap > most ? gap - most : undefined,
    line: { value: Math.max(MIN_LINE, tw(gap)), rule: 'atLeast' },
    grow: Math.max(2, Math.min(144, Math.round((gap / simpleRatio) * 1.5))),
  };
};

/** Encolhe as linhas sem texto da tabela até a soma das alturas caber em `avail`. */
const rowHasText = (r: TIR['rows'][number]) => r.cells.some((c) => allParagraphs(c.children).some((p) => p.runs.some((x) => x.kind === 'text')));

/**
 * Linhas vazias no fim são só o respiro até o pé da folha: encolhem
 * primeiro, sem mexer no resto; a última com texto em cima perde o vazio de
 * baixo (vira "pelo menos" menor — o Word nunca corta o texto).
 */
const shrinkTail = (t: TIR, spare: number, pinCentered = false) => {
  for (let i = t.rows.length - 1; i > 0 && spare > 0; i--) {
    const r = t.rows[i];
    // Cor de fundo pode encolher (enfeite que desce até o pé da folha); imagem não.
    if (r.cells.some((c) => c.backdrop)) break;
    const cut = Math.min(spare, Math.max(0, (r.height ?? 0) - 2));
    if (rowHasText(r)) {
      // Texto em cima e vazio embaixo (último card do slide, 2306e183): a
      // altura vira "pelo menos" menor — o Word nunca corta o texto, só tira
      // o vazio. Texto centralizado/embaixo subiria: fica como está — ou,
      // com pinCentered (o "31" centralizado ao lado do título da lista), vai
      // pro alto com o vão de cima que tinha, e fica no mesmo lugar.
      const moving = r.cells.filter((c) => c.vAlign && c.vAlign !== 'top');
      if (moving.length && (!pinCentered || moving.some((c) => c.vAlign !== 'center' || !c.children.every((k) => k.kind === 'p' && frozenLine(k) !== null)))) break;
      for (const c of moving) {
        const ps = c.children as PIR[];
        const h = ps.reduce((a, p) => a + frozenLine(p)! + (p.spaceBefore ?? 0) + (p.spaceAfter ?? 0), 0);
        const [mt, , mb] = c.margins ?? [0, 0, 0, 0];
        c.vAlign = 'top';
        c.children = withGap(c.children, Math.max(0, ((r.height ?? 0) - mt - mb - h) / 2));
      }
      // O vazio de baixo da linha é o espaço interno (vira espaço depois do
      // parágrafo): ele encolhe junto, senão a linha continuava do mesmo tamanho.
      if (pinCentered) {
        for (const c of r.cells) {
          if (c.margins && c.margins[2] > 4) c.margins = [c.margins[0], c.margins[1], Math.max(4, c.margins[2] - cut), c.margins[3]];
          const tail = c.children[c.children.length - 1];
          if (tail?.kind === 'p' && tail.spacer !== undefined && !tail.runs.length) tail.spacer = Math.max(1, tail.spacer - cut);
        }
      }
      r.height = (r.height ?? 0) - cut;
      r.exact = false;
      break;
    }
    r.height = (r.height ?? 0) - cut;
    r.exact = true;
    spare -= cut;
  }
};

const fitRows = (t: TIR, avail: number) => {
  // Folga embaixo do slide: o espaço interno de baixo da última linha
  // encolhe (o texto do Word é um pouco maior e o slide transbordava).
  const last = t.rows[t.rows.length - 1];
  for (const c of last?.cells ?? []) if (c.margins && c.margins[2] > 8) c.margins = [c.margins[0], c.margins[1], Math.max(8, c.margins[2] - 24), c.margins[3]];
  const hasText = rowHasText;
  // Folga a mais: o Word desenha as linhas de texto alguns pontos mais altas;
  // 16px não bastava e a última linha ia sozinha pra uma folha em branco
  // (AKAD 2306e183).
  shrinkTail(t, t.rows.reduce((a, r) => a + (r.height ?? 0), 0) - (avail - 32));
  const total = t.rows.reduce((a, r) => a + (r.height ?? 0), 0);
  let excess = total - avail;
  if (excess <= 0) return;
  const textless = t.rows.filter((r) => !hasText(r));
  const room = textless.reduce((a, r) => a + Math.max(0, (r.height ?? 0) - 2), 0);
  const k = room ? Math.min(1, excess / room) : 0;
  for (const r of textless) {
    const cut = Math.max(0, (r.height ?? 0) - 2) * k;
    r.height = (r.height ?? 0) - cut;
    r.exact = true;
    excess -= cut;
  }
  // Ainda passa (linha única com texto, o slide inteiro): a altura mínima
  // das linhas com texto diminui — o conteúdo é que manda ("pelo menos").
  if (excess > 0.5) {
    const rest = t.rows.filter((r) => !textless.includes(r) && (r.height ?? 0) > 0);
    const sum = rest.reduce((a, r) => a + (r.height ?? 0), 0);
    for (const r of rest) r.height = Math.max(1, (r.height ?? 0) - (excess * (r.height ?? 0)) / sum);
  }
};


const leaves = (nodes: LayoutNode[]): LayoutNode[] =>
  nodes.flatMap((n) => (n.k === 'box' && !decorated(n) && !n.bgImage ? leaves(n.kids) : [n]));

/**
 * Caixa com peças soltas (posição absoluta) dentro: é ela — só ela — que vira
 * composição (desenho capturado + texto por cima). O resto do bloco segue em
 * tabela/forma nativa.
 */
/**
 * Linha flex do Studio (cards lado a lado): cada filho é uma coluna, inteira.
 * Fatiar por faixas horizontais separava os cabeçalhos dos corpos dos cards
 * em tabelas diferentes — as larguras não batiam e o card desalinhava.
 */
const rowFlex = (n: LayoutNode): boolean =>
  n.k === 'box' &&
  /flex/.test(n.layout.display) &&
  !/column/.test(n.layout.dir) &&
  n.kids.length >= 2 &&
  !n.kids.some((k) => k.abs) &&
  bands(n.kids, 'x').length === n.kids.length;

/**
 * Retângulo colorido solto com peças soltas em cima (padrão do Figma: fundo
 * e conteúdo posicionados à parte) → o retângulo vira a caixa pintada que
 * contém essas peças. Aí o card é tabela com fundo preenchido, não forma.
 */
const nestShapes = (n: LayoutNode): LayoutNode => {
  if (n.k !== 'box') return n;
  let kids = n.kids.map(nestShapes);
  const shapes = kids.filter((k) => k.k === 'shape' && !isLine(k) && (k as { fill?: string }).fill);
  for (const shape of shapes.sort((a, b) => a.box.w * a.box.h - b.box.w * b.box.h)) {
    const at = kids.indexOf(shape);
    if (at < 0) continue;
    // Só o que é desenhado por cima dele (depois, na ordem) e está dentro.
    const inside = kids.filter((k, i) => i > at && contains(shape.box, k.box));
    // Só é fundo de card se tem texto em cima. Forma só com ícone (a bola
    // branca com a seta entre dois cards) é enfeite: vai como desenho.
    if (!inside.some(hasText)) continue;
    const box = {
      ...(shape as Extract<LayoutNode, { k: 'shape' }>),
      k: 'box',
      kids: inside,
      layout: { display: 'block', dir: 'row', alignItems: 'normal', justify: 'normal', textAlign: 'left' },
      nested: true,
    } as LayoutNode;
    // No lugar da forma: a ordem de empilhamento continua a mesma.
    kids = kids.flatMap((k) => (k === shape ? [box] : inside.includes(k) ? [] : [k]));
  }
  return { ...n, kids };
};

/**
 * SVG que é só um retângulo (cantos arredondados ou não) de cor lisa — fundo
 * exportado do Figma como imagem (o selo do número e a faixa do título do
 * capítulo). Devolve a cor: vira preenchimento de célula, como a equipe
 * monta, em vez de arte atrás do texto (que desalinha no Word).
 */
type SvgRect = { x: number; y: number; w: number; h: number; fill: string };

/** Uma peça do SVG que é retângulo (cantos arredondados ou não) de cor lisa, nas coordenadas do SVG. */
const rectOf = (tag: string, attrs: string): SvgRect | null => {
  const fill = attrs.match(/fill="#([0-9a-f]{6})"/i)?.[1]?.toLowerCase();
  if (!fill || /stroke="(?!none)/i.test(attrs) || /opacity="0?\.\d/i.test(attrs) || /transform=/i.test(attrs)) return null;
  if (tag === 'rect') {
    const n = (k: string, d = NaN) => Number(attrs.match(new RegExp(`\\b${k}="(-?[\\d.]+)"`))?.[1] ?? d);
    const w = n('width');
    const h = n('height');
    return w > 0 && h > 0 ? { x: n('x', 0), y: n('y', 0), w, h, fill } : null;
  }
  if (tag !== 'path') return null;
  const d = attrs.match(/\bd="([^"]+)"/)?.[1] ?? '';
  const cmds = d.match(/[a-z]/gi) ?? [];
  const curves = cmds.filter((c) => /[csqa]/i.test(c)).length;
  const straight = cmds.filter((c) => /[hvl]/i.test(c)).length;
  if (cmds.length > 16 || curves > 4 || straight < 2) return null;
  if (/[mlhvcsqaz]/.test(d)) return null; // comandos relativos: sem medir com segurança
  const xs: number[] = [];
  const ys: number[] = [];
  let cx = 0;
  let cy = 0;
  const curvesAt: number[][] = [];
  for (const [, c, args] of d.matchAll(/([MLHVCSQTAZ])([^MLHVCSQTAZ]*)/g)) {
    const v = (args.match(/-?[\d.]+(?:e-?\d+)?/gi) ?? []).map(Number);
    if (c === 'H') v.forEach((x) => xs.push((cx = x)));
    else if (c === 'V') v.forEach((y) => ys.push((cy = y)));
    else if (c === 'A') return null;
    else if (c === 'L') {
      // Retângulo só tem traço reto na horizontal ou vertical (o pino em gota tem diagonais).
      for (let i = 0; i + 1 < v.length; i += 2) {
        if (Math.abs(v[i] - cx) > 0.5 && Math.abs(v[i + 1] - cy) > 0.5) return null;
        xs.push((cx = v[i]));
        ys.push((cy = v[i + 1]));
      }
    } else if (c === 'C') {
      for (let i = 0; i + 5 < v.length; i += 6) {
        curvesAt.push([cx, cy, v[i + 4], v[i + 5]]);
        xs.push((cx = v[i + 4]));
        ys.push((cy = v[i + 5]));
      }
    } else for (let i = 0; i + 1 < v.length; i += 2) { xs.push((cx = v[i])); ys.push((cy = v[i + 1])); }
  }
  if (!xs.length || !ys.length) return null;
  const x = Math.min(...xs);
  const y = Math.min(...ys);
  const w = Math.max(...xs) - x;
  const h = Math.max(...ys) - y;
  if (w <= 0 || h <= 0) return null;
  // Canto arredondado: cada curva é pequena e liga dois lados.
  if (curvesAt.some(([x0, y0, x1, y1]) => Math.abs(x1 - x0) > w * 0.5 || Math.abs(y1 - y0) > h * 0.5)) return null;
  return { x, y, w, h, fill };
};

/**
 * SVG feito só de retângulos de cor lisa (fundo de cabeçalho/selo exportado
 * do Figma). Devolve os retângulos e o tamanho do SVG, ou null.
 */
const svgRects = (svg: Buffer): { W: number; H: number; rects: SvgRect[] } | null => {
  const src = svg.toString('utf8');
  if (src.length > 8000 || /<(image|text|linearGradient|radialGradient|pattern|mask|filter|use)\b/i.test(src)) return null;
  const vb = src.match(/viewBox="\s*[-\d.]+\s+[-\d.]+\s+([\d.]+)\s+([\d.]+)/);
  if (!vb) return null;
  const shapes = [...src.matchAll(/<(path|rect|circle|ellipse|polygon|polyline|line)\b([^>]*)>/gi)];
  if (!shapes.length || shapes.length > 8) return null;
  const rects: SvgRect[] = [];
  for (const [, tag, attrs] of shapes) {
    const r = rectOf(tag.toLowerCase(), attrs);
    if (!r) return null;
    rects.push(r);
  }
  return { W: Number(vb[1]), H: Number(vb[2]), rects };
};

/** SVG que é um retângulo só, cobrindo tudo: a cor dele. */
const solidRect = (svg: Buffer): string | null => {
  const r = svgRects(svg);
  if (!r || r.rects.length !== 1) return null;
  const [q] = r.rects;
  return q.w >= r.W * 0.9 && q.h >= r.H * 0.9 ? q.fill : null;
};

/** Troca imagens que são só um retângulo de cor por forma com preenchimento. */
const solidify = async (n: LayoutNode, ctx: Ctx): Promise<LayoutNode> => {
  if (n.k === 'img') {
    const image = await ctx.assets.image(n.src, n.box.w, n.box.h);
    const fill = image?.svg ? solidRect(image.svg) : null;
    return fill ? ({ k: 'shape', id: n.id, box: n.box, fill, abs: n.abs } as LayoutNode) : n;
  }
  if (n.k !== 'box') return n;
  let kids = await Promise.all(n.kids.map((k) => solidify(k, ctx)));
  // Fundo em SVG feito de retângulos lisos (cabeçalho "Lance fixo"): os
  // retângulos viram formas por baixo das peças — preenchimento de célula.
  if (n.bgImage && /\.svg(\?|$)/i.test(n.bgImage)) {
    const image = await ctx.assets.image(n.bgImage, n.box.w, n.box.h);
    const r = image?.svg ? svgRects(image.svg) : null;
    if (r) {
      const sx = n.box.w / r.W;
      const sy = n.box.h / r.H;
      const shapes = r.rects.map((q, i) => {
        const x0 = Math.max(n.box.x, n.box.x + q.x * sx);
        const y0 = Math.max(n.box.y, n.box.y + q.y * sy);
        const x1 = Math.min(right(n.box), n.box.x + (q.x + q.w) * sx);
        const y1 = Math.min(bottom(n.box), n.box.y + (q.y + q.h) * sy);
        return { k: 'shape', id: -1 - i, box: { x: x0, y: y0, w: x1 - x0, h: y1 - y0 }, fill: q.fill, abs: true } as LayoutNode;
      }).filter((q) => q.box.w > 0.5 && q.box.h > 0.5);
      kids = [...shapes, ...kids];
      return { ...n, bgImage: undefined, paint: false, kids };
    }
  }
  // Caixa que só embrulhava a imagem: assume a forma (a posição é a dela).
  if (kids.length === 1 && kids[0].k === 'shape' && !decorated(n)) return { ...kids[0], box: n.box, abs: n.abs || kids[0].abs };
  return { ...n, kids };
};

const overlaps = (a: Box, b: Box) => {
  const w = Math.min(right(a), right(b)) - Math.max(a.x, b.x);
  const h = Math.min(bottom(a), bottom(b)) - Math.max(a.y, b.y);
  return w > 1 && h > 1 && w * h > 0.1 * Math.min(a.w * a.h, b.w * b.h);
};
const overflow = (k: Box, n: Box) => Math.max(n.x - k.x, n.y - k.y, right(k) - right(n), bottom(k) - bottom(n));
/**
 * Só quando as peças soltas se sobrepõem de verdade (texto sobre desenho, a
 * bola sobre dois cards) ou vazam muito da caixa (ícone de 80px num título de
 * 22px). Posição absoluta que só posiciona (layout do Figma: número e título
 * lado a lado, linha embaixo) continua tabela nativa — a linha vira borda.
 */
const complexRoot = (n: LayoutNode): boolean => {
  if (n.k !== 'box') return false;
  const kids = n.kids;
  // Compara o que se vê (textos, selos, fundos), não as caixas invisíveis que
  // embrulham: o ícone no canto vazio de um card não é sobreposição.
  const seen = (k: LayoutNode) => leaves([k]).filter((l) => !isLine(l));
  const overlapping = (loose: boolean) => kids.some((a, i) => kids.some((b, j) => j > i && (loose || a.abs || b.abs) && seen(a).some((x) => seen(b).some((y) => overlaps(x.box, y.box)))));
  // Linha flex com peças encavaladas por margem negativa (o "+" e o "=" em
  // cima das bordas dos cards da CAIXA): fatiar em tabela virava escada.
  if (!kids.some((k) => k.abs)) return /flex/.test(n.layout.display) && !/column/.test(n.layout.dir) && overlapping(true);
  if (overlapping(false)) return true;
  // Composição livre do Figma: todas as peças soltas, com texto E desenho
  // solto (barra de progresso, pinos, ícones) — fatiar em tabela perdia os
  // desenhos (a barra e as legendas do "Análise de crédito" sumiam).
  const drawing = (k: LayoutNode): boolean =>
    k.k === 'img' || k.k === 'raster' || (k.k === 'shape' && !isLine(k)) || (k.k === 'box' && !hasText(k) && k.kids.length > 0);
  if (kids.length >= 3 && kids.every((k) => k.abs) && kids.some(hasText) && kids.filter(drawing).length >= 2) return true;
  // Sumário montado no Figma: textos soltos com linhas finas embaixo — grade
  // única, linhas como borda de baixo (antes viravam parágrafos soltos).
  if (kids.length >= 3 && kids.every((k) => k.abs) && kids.some(hasText) && kids.filter(isLine).length >= 2) return true;
  // Vazamento só conta pra desenho (ícone de 80px num título de 22px); texto
  // posicionado fora da caixa é só o jeito do Figma de posicionar.
  return kids.some((k) => k.abs && !hasText(k) && overflow(k.box, n.box) > Math.max(16, 0.4 * Math.min(k.box.w, k.box.h)));
};

/** Agrupa intervalos que se sobrepõem (em y ou x) em faixas. */
const bands = (items: LayoutNode[], axis: 'y' | 'x'): LayoutNode[][] => {
  const start = (n: LayoutNode) => (axis === 'y' ? n.box.y : n.box.x);
  const end = (n: LayoutNode) => (axis === 'y' ? bottom(n.box) : right(n.box));
  const sorted = [...items].sort((a, b) => start(a) - start(b));
  const out: LayoutNode[][] = [];
  let limit = -Infinity;
  for (const n of sorted) {
    if (out.length && start(n) < limit - TOL) {
      out[out.length - 1].push(n);
      limit = Math.max(limit, end(n));
    } else {
      out.push([n]);
      limit = end(n);
    }
  }
  return out;
};

const union = (items: LayoutNode[]): Box => {
  const x = Math.min(...items.map((n) => n.box.x));
  const y = Math.min(...items.map((n) => n.box.y));
  return { x, y, w: Math.max(...items.map((n) => right(n.box))) - x, h: Math.max(...items.map((n) => bottom(n.box))) - y };
};

// ---------------------------------------------------------------------------
// Texto
// ---------------------------------------------------------------------------

/**
 * Entrelinha automática do Word (a equipe edita em "Simples"): cresce e
 * encolhe com a fonte. Igual à natural da fonte → Simples; o Studio mais
 * aberto (1,65 na Caixa) → Múltiplos com o fator que dá a mesma altura. A
 * altura natural é a do Windows (usWin), onde a equipe e os clientes editam.
 */
const lineOf = (para: Para, face: Face | null): PIR['line'] => {
  if (!para.lineHeight) return undefined;
  // Altura natural no tamanho que o Word usa (meio ponto: 11px = 8,25pt vira
  // 8,5pt). Com o tamanho do CSS a linha saía 3% mais alta e, numa tabela de
  // 40 linhas, a última ia pra folha seguinte (AKAD 2306e183).
  const natural = (face?.lineHeight ?? 1.2) * wordPx(para.fontSize);
  const m = para.lineHeight / natural;
  // Igual à natural: Simples. Diferente: Múltiplos com o fator exato (a
  // linha de uma linha só com fator < 1 é tratada em oneLineSpacing).
  return { value: Math.abs(m - 1) < 0.02 ? 240 : Math.round(240 * Math.max(0.8, m)), rule: 'auto' };
};

/**
 * Espaçamento entre letras que faz o trecho ocupar no Word a mesma largura do
 * Studio (o Chromium arredonda o avanço de cada letra; o Word não). Inclui o
 * letter-spacing do CSS. twips por caractere; undefined sem métrica.
 */
const spacingOf = (r: Run, face: Face | null, ctx: Ctx, justified = false): number | undefined => {
  // O Word só aceita meio ponto (13px = 9,75pt vira 10pt, 2,5% mais largo): a diferença entra no espaçamento.
  const px = fitLetterSpacing(r, face, ctx.fonts.data, halfPt(r.size) / 1.5, justified);
  return px === undefined ? undefined : Math.round(px * 15);
};

// ---------------------------------------------------------------------------
// Listas manuais: "i)", "(ii)", "a.", "3)" digitados como texto no Studio
// viram numeração do Word — duplicou a linha, o número já vem certo.
// ---------------------------------------------------------------------------

const MARKER = /^\s*(\(?)([ivxlcdm]+|[a-z]|\d{1,2})([).])(\s*)/i;
const ROMAN: Record<string, number> = { i: 1, v: 5, x: 10, l: 50, c: 100, d: 500, m: 1000 };
const romanValue = (s: string): number | null => {
  const v = [...s.toLowerCase()].map((c) => ROMAN[c]);
  let total = 0;
  for (let i = 0; i < v.length; i++) total += v[i] < (v[i + 1] ?? 0) ? -v[i] : v[i];
  return total > 0 && total < 40 ? total : null;
};

/** Marcador → formato e valor. Letra única que também é romano (i, v, x) decide pela sequência em andamento. */
const parseMarker = (token: string, ctx: Ctx): { format: ListFormat; value: number } | null => {
  const upper = token === token.toUpperCase() && /[a-z]/i.test(token);
  if (/^\d+$/.test(token)) return { format: 'decimal', value: Number(token) };
  const letter = { format: (upper ? 'upperLetter' : 'lowerLetter') as ListFormat, value: token.toLowerCase().charCodeAt(0) - 96 };
  const roman = /^[ivxlcdm]+$/i.test(token) ? romanValue(token) : null;
  const seq = ctx.seq && ctx.lists.get(ctx.seq.key);
  if (token.length === 1 && seq?.format.endsWith('Letter') && letter.value === ctx.seq!.value + 1) return letter;
  if (roman) return { format: upper ? 'upperRoman' : 'lowerRoman', value: roman };
  return token.length === 1 ? letter : null;
};

/**
 * Numeração do item de lista. <ul>/<ol> usam as listas genéricas. Lista do
 * Figma (com `group`) numerada: a mesma sequência de formatos do Studio por
 * nível (1. → a. → i.) e uma instância por lista, que recomeça em 1 como lá.
 */
const listNumbering = (list: NonNullable<Para['list']>, ctx: Ctx): PIR['numbering'] => {
  const level = Math.min(list.level, 8);
  if (list.kind === 'bullet') return { ref: 'bullet', level };
  if (list.group === undefined) return { ref: 'decimal', level };
  let instance = ctx.figmaLists.get(list.group);
  if (instance === undefined) {
    instance = ++ctx.instances;
    ctx.figmaLists.set(list.group, instance);
  }
  return { ref: 'figma-ordered', level, instance };
};

/**
 * Parágrafo que começa com marcador de lista: tira o marcador do texto e
 * devolve a numeração (instância nova quando a sequência recomeça no 1).
 * Marcador fora de sequência (pulou número) fica como texto.
 */
const takeMarker = (p: PIR, ctx: Ctx): boolean => {
  const first = p.runs.find((r) => r.kind === 'text') as Extract<RunIR, { kind: 'text' }> | undefined;
  if (!first || p.numbering) return false;
  const m = first.text.match(MARKER);
  if (!m) return false;
  const alone = p.runs.filter((r) => r.kind === 'text').map((r) => (r as { text: string }).text).join('').trim() === m[0].trim();
  // Marcador no começo de frase precisa de espaço depois ("(i) O pedido"); sozinho, basta ele.
  if (!alone && !m[4]) return false;
  const parsed = parseMarker(m[2], ctx);
  if (!parsed) return false;
  const suffix = alone ? 'nothing' : 'space';
  // Nome sem símbolo: a lib docx monta regex com ele.
  const key = `${parsed.format}-${m[1] ? 'paren' : ''}${m[3] === ')' ? 'close' : 'dot'}-${suffix}`;
  let instance: number;
  if (ctx.seq?.key === key && parsed.value === ctx.seq.value + 1) instance = ctx.seq.instance;
  else if (parsed.value === 1) instance = ++ctx.instances;
  else return false;
  ctx.lists.set(key, { format: parsed.format, before: m[1], after: m[3], suffix });
  ctx.seq = { key, value: parsed.value, instance };
  first.text = first.text.slice(m[0].length);
  if (!first.text) {
    p.runs.splice(p.runs.indexOf(first), 1);
    const next = p.runs.find((r) => r.kind === 'text') as { text: string } | undefined;
    if (next) next.text = next.text.replace(/^\s+/, '');
  }
  p.mark = { run: { ...first.run, letterSpacing: first.spacing !== undefined ? first.spacing / 15 : first.run.letterSpacing }, face: first.face };
  p.numbering = { ref: `list:${key}`, level: 0, instance };
  return true;
};

/**
 * Número de cláusula digitado à mão ("13.9." num selo) que continua a
 * sequência automática: vira item da lista de cláusulas do Word — senão os
 * subitens automáticos seguintes saíam "13.8.1" (o Word não sabia do 13.9).
 */
const manualClause = (node: Extract<LayoutNode, { k: 'text' }>, p: PIR, ctx: Ctx): boolean => {
  const text = p.runs.map((r) => (r.kind === 'text' ? r.text : '')).join('').trim();
  const m = node.paras.length === 1 && text.match(/^(\d+(?:\.\d+){0,2})\.?$/);
  if (!m || !ctx.clauses.length) return false;
  const parts = m[1].split('.').map(Number);
  const level = parts.length - 1;
  const expected = [...ctx.clauses.slice(0, level), (ctx.clauses[level] ?? 0) + 1];
  if (parts.join('.') !== expected.join('.')) return false;
  // Número digitado é decimal (caminho 1.2.3): só entra num nível sem estilo.
  if ((ctx.clauseFormats[level] ?? '') !== '') return false;
  ctx.clauseFormats[level] ??= '';
  const first = p.runs.find((r) => r.kind === 'text') as Extract<RunIR, { kind: 'text' }>;
  p.mark = { run: { ...first.run, letterSpacing: first.spacing !== undefined ? first.spacing / 15 : first.run.letterSpacing }, face: first.face };
  p.runs = [];
  p.numbering = { ref: 'clauses', level, instance: ctx.clauseInstance };
  ctx.clauses = parts;
  return true;
};

/**
 * Linha única. Entrelinha do Studio maior que a da fonte ("15" de 24px numa
 * linha de 54px): o navegador divide a sobra metade em cima, metade
 * embaixo; em Múltiplos o Word põe toda embaixo e o texto sobe. Então:
 * Simples + a sobra como espaço antes/depois.
 * Mais apertada que a fonte (título de 80px numa linha de 73px): Múltiplos
 * com o fator exato — em Simples a linha crescia ~30% e empurrava a página.
 * O navegador corta metade do aperto em cima; o Word, em Múltiplos < 1, corta
 * mais (encolhe a subida da letra junto): a linha desce 1/4 do aperto, como
 * espaço antes (medido no Word, fonte com as métricas iguais no Mac e no
 * Windows). Linha empilhada embaixo de outra igual (título do Figma, um
 * texto por linha): a distância entre as linhas é a do desenho.
 * Texto de várias linhas segue em Múltiplos (a sobra vai entre as linhas).
 */
const oneLineSpacing = (para: Para, face: Face | null, wrapped: boolean): Pick<PIR, 'line' | 'spaceBefore' | 'spaceAfter' | 'tight' | 'studio'> => {
  const line = lineOf(para, face);
  if (wrapped || !line || line.value === 240 || !para.lineHeight || para.runs.some((r) => r.br)) return { line, studio: para.lineHeight ?? undefined };
  const natural = (face?.lineHeight ?? 1.2) * wordPx(para.fontSize);
  const step = stacked.get(para);
  if (line.value < 240 || step) {
    const value = Math.round((240 * (step ?? para.lineHeight)) / natural);
    const cut = step ? 0 : (natural - para.lineHeight) / 4;
    return { line: { value, rule: 'auto' }, spaceBefore: cut || undefined, tight: cut || undefined };
  }
  const half = (para.lineHeight - natural) / 2;
  return { line: { value: 240, rule: 'auto' }, spaceBefore: half, spaceAfter: half };
};

const textToParagraphs = (node: Extract<LayoutNode, { k: 'text' }>, region: Box, ctx: Ctx): PIR[] => {
  const out: PIR[] = [];
  const indentLeft = node.box.x - region.x;
  // A largura só manda na quebra quando o texto quebrou linha no Studio; aí
  // vale ela (com folga de 2px pra diferença mínima de métrica). Texto de uma
  // linha fica livre — prender a largura exata quebrava palavra ("Banc|o").
  const lh = node.paras[0]?.lineHeight ?? node.paras[0]?.fontSize * 1.2;
  const wrapped = !isOneLine(node);
  void lh;
  // Uma linha que no Studio passa da área (título da capa até 60px da borda,
  // margem de 67px): avança um pouco na margem em vez de quebrar.
  const over = (node.inkRight ?? right(node.box)) + 8 - right(region);
  const indentRight = wrapped ? Math.max(0, right(region) - right(node.box) - 2) : over > 0 ? -Math.min(over, 24) : 0;
  // Uma linha centralizada/à direita: o centro (ou a borda direita) fica onde
  // estava, com folga dos dois lados pra não quebrar se o Word desenhar maior.
  const slack = node.box.w * 0.15 + 4;
  const rightRoom = Math.max(0, right(region) - right(node.box));
  const oneLine = (align: Para['align']) =>
    wrapped || (align !== 'center' && align !== 'right')
      ? null
      : align === 'center'
        ? { left: Math.max(0, indentLeft - slack), right: Math.max(0, rightRoom - slack) }
        : { left: Math.max(0, indentLeft - slack), right: rightRoom };
  // Margem de baixo do bloco com barra: vai pro que vem depois.
  let prevAfter = 0;
  node.paras.forEach((para) => {
    const runs: RunIR[] = [];
    let firstFace: Face | null = null;
    for (const r of para.runs) {
      if (r.br) {
        runs.push({ kind: 'br' });
        continue;
      }
      if (!r.t) continue;
      const face = ctx.fonts.resolve(r.font, r.weight, r.italic);
      if (face) ctx.used.add(face);
      if (face) {
        const key = `${face.family}|${halfPt(r.size)}`;
        ctx.usage.set(key, (ctx.usage.get(key) ?? 0) + r.t.length);
      }
      firstFace ??= face;
      runs.push({ kind: 'text', text: r.t, run: r, face, spacing: spacingOf(r, face, ctx, para.align === 'both') });
    }
    const first = para.runs.find((r) => !r.br) as Run | undefined;
    out.push({
      kind: 'p',
      runs,
      align: para.align,
      indentLeft: para.list && para.x !== undefined ? para.x - region.x : oneLine(para.align)?.left ?? indentLeft,
      // Marcador pendurado fora do item (lista sem padding): ~1 em antes do texto.
      hanging: para.list && para.x !== undefined ? Math.max(0, Math.min((para.indent ?? 0) >= 4 ? para.indent! : para.fontSize * 1.1, para.x - region.x)) : undefined,
      indentRight: oneLine(para.align)?.right ?? indentRight,
      ...oneLineSpacing(para, firstFace, wrapped),
      mark: first ? { run: first, face: firstFace } : undefined,
      numbering: para.list ? listNumbering(para.list, ctx) : undefined,
      single: !wrapped && node.paras.length === 1 && !para.runs.some((r) => r.br) ? true : undefined,
    });
    // Bloco com barra à esquerda: borda de parágrafo do Word (editável, segue
    // o texto), texto onde estava, e o espaço em volta do bloco.
    if (para.rule) {
      const p = out[out.length - 1];
      const { x, w, color, pad, style } = para.rule;
      const [mt, pt, pb, mb] = para.gap ?? [0, 0, 0, 0];
      p.indentLeft = Math.max(0, x + w + pad - region.x);
      p.borderLeft = { w, color, style, space: pad, inner: [pt, pb] };
      // Padding fica dentro da barra (espaço do parágrafo); margem fica fora:
      // o Word junta itens seguidos de borda igual numa barra contínua — um
      // espaçador sem borda entre eles separa, como no Studio.
      p.spaceBefore = (p.spaceBefore ?? 0) + pt;
      p.spaceAfter = (p.spaceAfter ?? 0) + pb;
      // Margens vizinhas colapsam (vale a maior), como no navegador.
      const outside = Math.max(mt, prevAfter);
      if (out[out.length - 2]?.borderLeft) out.splice(out.length - 1, 0, spacer(Math.max(0.5, outside)));
      else p.spaceBefore += outside;
      prevAfter = mb;
    } else if (prevAfter) {
      out[out.length - 1].spaceBefore = (out[out.length - 1].spaceBefore ?? 0) + prevAfter;
      prevAfter = 0;
    }
  });
  if (out.length && !node.autonumber && !manualClause(node, out[0], ctx)) takeMarker(out[0], ctx);
  if (node.autonumber) {
    const level = node.autonumber.split('.').filter(Boolean).length - 1;
    const target = out[0] ?? { kind: 'p', runs: [] };
    if (!out.length) out.push(target);
    // Selo do número (fundo escuro no próprio número, sem caixa em volta):
    // sombreamento do parágrafo, que só tem o número.
    if (node.autonumberFill && !target.runs.some((r) => r.kind === 'text' && r.text.trim())) {
      target.shade = node.autonumberFill.color;
      target.align = 'center';
      target.line = { value: tw(node.autonumberFill.box.h), rule: 'exact' };
    }
    // O número é do Word (lista multinível), não texto: a próxima cláusula
    // criada no Word já sai numerada, com a cara do selo (a numeração herda a
    // formatação da marca de parágrafo).
    // Studio recomeçou em 1 (anexo depois do contrato): numeração nova no Word.
    const parts = node.autonumber.split('.').filter(Boolean).map(Number);
    const format = CLAUSE_FORMATS[node.autonumberFormat ?? ''] ? node.autonumberFormat ?? '' : '';
    const clauseLevel = Math.max(0, Math.min(level, CLAUSE_LEVELS - 1));
    // Studio recomeçou em 1 (anexo depois do contrato): numeração nova no Word.
    const restart = level === 0 && parts[0] === 1 && ctx.clauses.length > 0;
    // O que a lista do Word escreveria aqui: o nível seguinte ao último número
    // dela (níveis acima vazios contam 1, como no Studio).
    const from = restart ? [] : ctx.clauses;
    const expected = [...Array.from({ length: clauseLevel }, (_, i) => from[i] || 1), (from[clauseLevel] ?? 0) + 1];
    if (level >= CLAUSE_LEVELS || parts.join('.') !== expected.join('.') || (ctx.clauseFormats[clauseLevel] ?? format) !== format) {
      // Número que a lista do Word não reproduz (override de anexo, recomeço
      // pelo meio, estilo diferente do que o nível já usa): vai como texto,
      // igual ao Studio, e a lista do Word não anda.
      const style = node.autonumberStyle;
      const run: Run = { ...(style ?? target.runs.find((r) => r.kind === 'text')?.run ?? ({} as Run)), t: '', link: null };
      const face = style ? ctx.fonts.resolve(style.font, style.weight, style.italic) : null;
      if (face) ctx.used.add(face);
      target.runs.unshift({ kind: 'text', text: node.autonumberText ?? node.autonumber, run, face });
      return out;
    }
    // O estilo do nível só se fixa com um item aceito.
    ctx.clauseFormats[clauseLevel] ??= format;
    if (restart) ctx.clauseInstance = ++ctx.instances;
    target.numbering = { ref: 'clauses', level: clauseLevel, instance: ctx.clauseInstance };
    ctx.clauses = parts;
    const style = node.autonumberStyle;
    if (style) {
      const run: Run = { ...style, t: '', link: null };
      const face = ctx.fonts.resolve(style.font, style.weight, style.italic);
      // O número desenhado pelo Word também sai no meio ponto arredondado
      // ("7.1.1" 2,5% mais largo não cabia no selo): compensa no espaçamento.
      const sp = spacingOf({ ...style, t: node.autonumber, link: null }, face, ctx);
      if (sp !== undefined) run.letterSpacing = sp / 15;
      if (face) ctx.used.add(face);
      target.mark = { run, face };
      if (!target.runs.length && style.lineHeight && !target.shade) {
        target.line = lineOf({ lineHeight: style.lineHeight, fontSize: style.size, align: 'left', runs: [] }, face);
      }
    }
  }
  return out;
};

// ---------------------------------------------------------------------------
// Montagem por fatiamento
// ---------------------------------------------------------------------------

/**
 * Altura dos parágrafos que só existem porque o Word exige (âncora de imagem,
 * fim de célula, separador entre tabelas): 1/10 de ponto. Com 1pt cada, 16
 * linhas do Sumário somavam 60px e a página estourava.
 */
const MIN_LINE = 2;
const spacer = (px: number): PIR => ({ kind: 'p', runs: [], spacer: px, line: { value: Math.max(MIN_LINE, tw(px)), rule: 'exact' } });

/** Espaço vertical antes de um conteúdo: no parágrafo, ou um espaçador antes da tabela. */
const withGap = (out: OutIR[], gap: number): OutIR[] => {
  if (gap < 1 || !out.length) return out;
  const first = out[0];
  if (first.kind === 'p' && !first.spacer) {
    first.spaceBefore = (first.spaceBefore ?? 0) + gap;
    return out;
  }
  return [spacer(gap), ...out];
};

/**
 * Tira `px` do vazio no alto do conteúdo (espaço antes, margem/altura da
 * primeira linha da tabela): bloco que começa atrás do cabeçalho do Word.
 */
const trimTop = (out: OutIR[], px: number) => {
  const first = out[0];
  if (!first || px <= 0) return;
  if (first.kind === 'p') {
    if (first.spacer !== undefined && !first.runs.length && out.length > 1) {
      const cut = Math.min(px, first.spacer);
      first.spacer -= cut;
      first.line = { value: Math.max(MIN_LINE, tw(first.spacer)), rule: 'exact' };
      trimTop(out.slice(1), px - cut);
      return;
    }
    first.spaceBefore = Math.max(0, (first.spaceBefore ?? 0) - px);
    return;
  }
  const row = first.rows[0];
  if (row.height) row.height = Math.max(1, row.height - px);
  for (const c of row.cells) {
    let rest = px;
    if (c.margins && c.margins[0] > 0) {
      const cut = Math.min(rest, c.margins[0]);
      c.margins = [c.margins[0] - cut, c.margins[1], c.margins[2], c.margins[3]];
      rest -= cut;
    }
    trimTop(c.children, rest);
  }
};

const renderRegion = async (nodes: LayoutNode[], region: Box, ctx: Ctx): Promise<OutIR[]> => {
  let items = flatten(nodes);
  // Linha fina solta vira borda inferior de parágrafo (o traço do Sumário).
  const lines = items.filter(isLine);
  items = items.filter((n) => !isLine(n));
  // Forma colorida que contém outros itens é o fundo deles: vira célula.
  for (const shape of items.filter((n) => n.k === 'shape' && !isLine(n))) {
    const inside = items.filter((n) => n !== shape && contains(shape.box, n.box));
    if (inside.length) {
      items = items.filter((n) => !inside.includes(n) && n !== shape);
      items.push({ ...(shape as Extract<LayoutNode, { k: 'shape' }>), k: 'box', kids: inside, layout: { display: 'block', dir: 'row', alignItems: 'normal', justify: 'normal', textAlign: 'left' }, nested: true } as LayoutNode);
    }
  }
  const out: OutIR[] = [];
  let cursor = region.y;
  const strokeOf = (line: LayoutNode) => ({ w: Math.max(0.5, line.box.h), color: (line as { fill?: string }).fill ?? '000000' });
  // Linha fina vira borda do conteúdo vizinho (célula da tabela ou
  // parágrafo) — nunca parágrafo solto: a equipe quer a linha na tabela.
  const edge = (items: OutIR[], side: 'top' | 'bottom', stroke: { w: number; color: string }): boolean => {
    const item = side === 'top' ? items[0] : items[items.length - 1];
    if (!item) return false;
    if (item.kind === 't') {
      const row = side === 'top' ? item.rows[0] : item.rows[item.rows.length - 1];
      for (const cell of row.cells) cell.borders = { ...cell.borders, [side]: stroke };
      return true;
    }
    if (item.spacer) return false;
    if (side === 'bottom' ? item.borderBottom : item.borderTop) return false;
    if (side === 'bottom') item.borderBottom = stroke;
    else item.borderTop = stroke;
    return true;
  };
  const take = (line: LayoutNode) => lines.splice(lines.indexOf(line), 1);
  for (const band of bands(items, 'y')) {
    const b = union(band);
    const rendered = await renderBand(band, { x: region.x, y: b.y, w: region.w, h: b.h }, ctx);
    // Linha logo acima (entre o conteúdo anterior e este): borda de cima.
    for (const line of lines.filter((l) => l.box.y >= cursor - TOL && bottom(l.box) <= b.y + TOL && b.y - bottom(l.box) <= 12)) {
      if (edge(rendered, 'top', strokeOf(line))) take(line);
    }
    out.push(...withGap(rendered, b.y - cursor));
    cursor = bottom(b);
    // Linha dentro da faixa ou logo abaixo: borda de baixo.
    for (const line of lines.filter((l) => l.box.y >= b.y - TOL && l.box.y <= cursor + 12)) {
      if (edge(rendered, 'bottom', strokeOf(line))) {
        take(line);
        cursor = Math.max(cursor, bottom(line.box));
      }
    }
  }
  // Linha sem vizinho (divisória entre dois vãos): parágrafo com borda.
  for (const line of lines.sort((a, b) => a.box.y - b.box.y)) {
    out.push({
      kind: 'p',
      runs: [],
      indentLeft: Math.max(0, line.box.x - region.x),
      indentRight: Math.max(0, right(region) - right(line.box)),
      spaceBefore: Math.max(0, line.box.y - cursor - 1),
      line: { value: 20, rule: 'exact' },
      borderBottom: strokeOf(line),
    });
    cursor = Math.max(cursor, bottom(line.box));
  }
  return out;
};

/**
 * Selo pequeno (círculo com um número, ≤64px e até 3 letras): vai como uma
 * imagem só, na frente, na linha do texto. Com a arte atrás do texto, o
 * fundo da célula do card cobria o círculo e sobrava o número solto (branco
 * no claro, invisível).
 */
const sealOf = async (nodes: LayoutNode[], box: Box, region: Box, ctx: Ctx): Promise<PIR | null> => {
  if (box.w > 64 || box.h > 64) return null;
  const inside = nodes.flatMap((n) => leaves([n])).filter((n) => contains(box, n.box));
  const texts = inside.flatMap(everyNode).filter((n): n is Extract<LayoutNode, { k: 'text' }> => n.k === 'text');
  const chars = texts.reduce((a, t) => a + t.paras.flatMap((p) => p.runs).reduce((b, r) => b + (r.t?.trim().length ?? 0), 0), 0);
  if (!texts.length || chars > 3) return null;
  // Pelas caixas também: texto solto direto numa caixa não tem elemento próprio.
  const whole = nodes.flatMap(everyNode).filter((n) => contains(box, n.box)).map((n) => n.id);
  const image = await ctx.assets.layers(-1, [], whole, box);
  if (!image) return null;
  return {
    kind: 'p',
    runs: [{ kind: 'img', image, w: box.w, h: box.h }],
    indentLeft: Math.max(0, box.x - region.x),
    line: { value: tw(box.h), rule: 'atLeast' },
    tiny: true,
  };
};

const renderBand = async (band: LayoutNode[], region: Box, ctx: Ctx): Promise<OutIR[]> => {
  // Arte (imagem/raster) que cobre outros itens é o fundo deles: célula com a
  // imagem atrás do texto, e o conteúdo por cima continua editável.
  const backdrop = band.find(
    (n) => (n.k === 'img' || n.k === 'raster') && band.some((o) => o !== n && hasText(o) && contains(n.box, o.box)),
  );
  if (backdrop && (backdrop.k === 'img' || backdrop.k === 'raster')) {
    const seal = await sealOf(band, backdrop.box, region, ctx);
    if (seal) {
      const rest = band.filter((o) => !contains(backdrop.box, o.box));
      return rest.length ? [seal, ...(await renderRegion(rest, region, ctx))] : [seal];
    }
    const image = backdrop.k === 'img' ? await ctx.assets.image(backdrop.src, backdrop.box.w, backdrop.box.h) : await ctx.assets.raster(backdrop.id, backdrop.box);
    const inside = band.filter((o) => o !== backdrop && contains(backdrop.box, o.box));
    const outside = band.filter((o) => o !== backdrop && !inside.includes(o));
    const children = await renderRegion(inside, backdrop.box, ctx);
    // Texto em cima da imagem: linha fixa, senão ele anda no Word do Mac (frozenLine).
    freezeLines(children, true);
    const table: TIR = {
      kind: 't',
      width: backdrop.box.w,
      indent: backdrop.box.x - region.x,
      rows: [{ height: backdrop.box.h, cells: [{ width: backdrop.box.w, backdrop: image ? { image, w: backdrop.box.w, h: backdrop.box.h } : undefined, children: children.length ? children : [{ kind: 'p', runs: [] }] }] }],
    };
    if (!outside.length) return [table];
    return [table, ...(await renderRegion(outside, region, ctx))];
  }
  const cols = bands(band, 'x');
  if (cols.length > 1) return [await renderColumns(cols, region, ctx, [])];
  // Enfeite com posição absoluta que invade as colunas vizinhas (o círculo
  // da seta entre dois cards) impede o corte: sai do corte e volta depois
  // no espaço entre as colunas.
  const overlays = band.filter((n) => n.abs && (n.k === 'img' || n.k === 'raster' || n.k === 'shape' || (n.k === 'box' && !hasText(n))));
  if (overlays.length && overlays.length < band.length) {
    const rest = bands(band.filter((n) => !overlays.includes(n)), 'x');
    if (rest.length > 1) return [await renderColumns(rest, region, ctx, overlays)];
  }
  if (band.length === 1) return renderItem(band[0], region, ctx);
  // Itens sobrepostos: texto por cima de imagem/forma decorativa. Mantém o
  // texto editável e empilha pela ordem vertical.
  const texts = band.filter((n) => n.k === 'text' || n.k === 'box');
  if (texts.length === band.length || texts.length === 0) {
    const out: OutIR[] = [];
    for (const n of [...band].sort((a, b) => a.box.y - b.box.y || a.box.x - b.box.x)) out.push(...(await renderItem(n, region, ctx)));
    return out;
  }
  const out: OutIR[] = [];
  for (const n of texts.sort((a, b) => a.box.y - b.box.y)) out.push(...(await renderItem(n, region, ctx)));
  return out;
};

/** Colunas lado a lado → uma tabela de uma linha, largura exata de cada célula. */
/** Só texto, centralizado na vertical dentro da própria caixa (rótulo flex). */
const centered = (nodes: LayoutNode[]): boolean => {
  const ls = leaves(nodes);
  return ls.length > 0 && ls.every((l) => l.k === 'text' && l.middle);
};

const renderColumns = async (cols: LayoutNode[][], region: Box, ctx: Ctx, overlays: LayoutNode[]): Promise<TIR> => {
  const boxes = cols.map(union);
  const left = boxes[0].x;
  const cells: CellIR[] = [];
  const rowBottom = Math.max(...boxes.map(bottom));
  const rowTop = Math.min(...boxes.map((b) => b.y));
  // A linha sai sem altura se as colunas que chegam ao pé dela terminam no
  // próprio conteúdo (a coluna mais alta é que dá a altura no Word).
  let natural = true;
  // Centralizado de verdade só se a geometria diz (folga igual em cima e embaixo).
  const alignOf = (b: Box): CellIR['vAlign'] => {
    const top = b.y - rowTop;
    const low = rowBottom - bottom(b);
    return top > 1.5 && Math.abs(top - low) < 2 ? 'center' : 'top';
  };
  for (let i = 0; i < cols.length; i++) {
    const start = i === 0 ? left : boxes[i].x;
    const end = i + 1 < cols.length ? boxes[i + 1].x : right(region);
    const width = Math.max(1, end - start);
    const col = cols[i];
    const colBox = boxes[i];
    const only = col.length === 1 ? col[0] : null;
    // Coluna que é uma caixa decorada ocupando a coluna: a própria célula
    // leva o fundo/borda/margem (sem tabela dentro de tabela à toa).
    // Só quando a caixa ocupa a altura da linha: um selo pequeno ao lado de
    // texto longo ("1.2") fica caixinha no topo da célula, não fundo da célula.
    // Também quando é a maior parte da altura (quadrado do ícone de 60px num
    // cabeçalho de 82px): no Word a célula pintada ocupa a linha toda e o
    // ícone fica centralizado — tabela dentro da célula desalinhava.
    // Círculo com ícone: imagem (forma arredondada com o ícone dentro saía
    // com o ícone fora do centro).
    if (only && only.k === 'box' && decorated(only) && !only.abs && !complexRoot(only) && !iconDisc(only) && only.box.h >= Math.min(rowBottom - rowTop - 1.5, (rowBottom - rowTop) * 0.6)) {
      const pad = cellPadding(only.box, only.pad ?? [0, 0, 0, 0], only.kids);
      const inner = { x: only.box.x + pad[3], y: only.box.y + pad[0], w: only.box.w - pad[1] - pad[3], h: only.box.h - pad[0] - pad[2] };
      const children = await renderRegion(only.kids, inner, ctx);
      const gapRight = end - right(only.box);
      const content = only.kids.length ? union(leaves(only.kids).length ? leaves(only.kids) : only.kids) : inner;
      const top = content.y - inner.y;
      const low = bottom(inner) - bottom(content);
      // Card com altura própria (mesmo mais baixo que o vizinho): a linha guarda o piso dele.
      if (!naturalHeight(only, pad)) natural = false;
      cells.push({
        width: only.box.w,
        ...(await paintOf(only as Decorated, pad, ctx)),
        margins: [pad[0], pad[1], pad[2], pad[3]],
        // Centro só se o conteúdo estava centralizado na caixa (folga igual).
        vAlign: centered(only.kids) || (top > 1.5 && Math.abs(top - low) < 2) ? 'center' : 'top',
        children: children.length ? children : [{ kind: 'p', runs: [] }],
      });
      if (gapRight >= 1) cells.push({ width: gapRight, children: [{ kind: 'p', runs: [] }], gap: true });
      continue;
    }
    // Coluna estreita só com desenho (a seta entre dois cards): a bola que no
    // Studio invade os cards não cabe no Word sem flutuar — sai; a seta fica
    // no tamanho dela, e a coluna cresce só o que ela precisa (tirando dos
    // vizinhos). Recortada junto com a bola, a seta saía espremida; com a
    // bola inteira, o vão ficava o dobro do Studio.
    // Coluna sem pintura: a altura vem das peças de dentro (cada caixa decorada
    // decide a sua); se elas param antes do pé, a sobra era altura fixa.
    const flow = col.filter((k) => !k.abs);
    if (bottom(colBox) >= rowBottom - 3 && (!flow.length || contentBottom(flow) < rowBottom - 3)) natural = false;
    const marks = only && !hasText(only) ? leaves(col).filter((l) => !(l.k === 'shape' && l.box.w > width + 1)) : [];
    const mark = marks.length === 1 && marks[0].k === 'img' ? marks[0] : null;
    if (only && mark && leaves(col).length > 1) {
      const vAlign = alignOf(mark.box);
      const [image] = await renderItem(mark, { x: mark.box.x, y: rowTop, w: mark.box.w, h: rowBottom - rowTop }, ctx);
      if (image?.kind === 'p') {
        image.align = 'center';
        image.indentLeft = 0;
        image.spaceBefore = vAlign === 'center' ? undefined : mark.box.y - rowTop;
        cells.push({ width, want: mark.box.w + 4, vAlign, children: [image] });
        continue;
      }
    }
    // Coluna só com desenho (a bola da seta entre dois cards): alinha pelo
    // desenho, não pela caixa que o embrulha (que tem a altura toda).
    const vAlign = centered(col) ? 'center' : alignOf(col.length === 1 && !hasText(col[0]) && leaves(col).length ? union(leaves(col)) : colBox);
    // Célula na largura da coluna; o vão até a próxima vira célula vazia
    // (é onde enfeites como a seta entre dois cards voltam).
    // Texto de uma linha (número do sumário, título curto) ocupa a largura
    // exata no Studio; o Word desenha um pouco mais largo e quebraria ("1|1").
    // Folga tirada do vão até a próxima coluna.
    const oneLine = col.every((n) => leaves([n]).every((l) => l.k !== 'text' || isOneLine(l)));
    const slack = oneLine ? Math.min(width - (right(colBox) - start), 6 + colBox.w * 0.15) : 0;
    const own = i + 1 < cols.length ? Math.max(1, Math.min(width, right(colBox) - start + Math.max(0, slack))) : width;
    const children = await renderRegion(col, { x: start, y: vAlign === 'center' ? colBox.y : rowTop, w: own, h: colBox.h }, ctx);
    fit(children, own);
    cells.push({ width: own, vAlign, children: children.length ? children : [{ kind: 'p', runs: [] }] });
    if (width - own >= 1) cells.push({ width: width - own, children: [{ kind: 'p', runs: [] }], gap: true });
  }
  for (const [i, c] of cells.entries()) {
    if (!c.want || c.want <= c.width) continue;
    for (const n of [cells[i - 1], cells[i + 1]]) {
      if (!n) continue;
      const take = Math.min((c.want - c.width) / (n === cells[i + 1] ? 1 : 2), n.width - 20);
      if (take <= 0) continue;
      n.width -= take;
      c.width += take;
    }
  }
  // Enfeites tirados do corte: a imagem (ou a que está dentro deles) volta no
  // espaço vazio onde cai o centro dela.
  const images = (n: LayoutNode): LayoutNode[] => (n.k === 'img' || n.k === 'raster' ? [n] : n.k === 'box' ? n.kids.flatMap(images) : []);
  for (const o of overlays.flatMap(images)) {
    const cx = o.box.x + o.box.w / 2;
    let x = left;
    for (const cell of cells) {
      if (cx >= x && cx < x + cell.width && cell.gap) {
        const [image] = await renderItem(o, { x, y: rowTop, w: cell.width, h: rowBottom - rowTop }, ctx);
        if (image?.kind === 'p') {
          image.align = 'center';
          image.indentLeft = 0;
          image.spaceBefore = Math.max(0, o.box.y - rowTop);
          cell.children = [image];
        }
        break;
      }
      x += cell.width;
    }
  }
  // Vão entre colunas vira margem da célula vizinha sem pintura (a equipe via
  // "colunas fantasma" de poucos px). Vão com enfeite, ou entre duas células
  // pintadas, continua célula.
  const emptyGap = (c: CellIR) => c.gap && c.children.every((k) => k.kind === 'p' && !k.runs.length);
  for (let i = cells.length - 1; i >= 0; i--) {
    const c = cells[i];
    if (!emptyGap(c)) continue;
    const next = cells[i + 1];
    const prev = cells[i - 1];
    const widen = (t: CellIR, side: 1 | 3) => {
      const m = t.margins ?? [0, 0, 0, 0];
      m[side] += c.width;
      t.margins = m;
      t.width += c.width;
      cells.splice(i, 1);
    };
    if (next && !painted(next)) widen(next, 3);
    else if (prev && !painted(prev)) widen(prev, 1);
    else if (!next) cells.splice(i, 1);
  }
  const width = cells.reduce((s, c) => s + c.width, 0);
  return {
    kind: 't',
    width,
    indent: left - region.x,
    rows: badgeRows(cells, rowBottom - rowTop).map((r) => ({ ...r, fit: natural })),
  };
};

/**
 * Selo pequeno no topo de uma célula ao lado de texto longo ("1.2" + a
 * cláusula): em vez de tabela dentro da célula, o número vira um parágrafo
 * com sombreamento (o fundo do selo) na própria célula — uma linha, sem
 * mesclagem (linha mesclada se partia entre páginas e o selo ficava órfão).
 */
const badgeRows = (cells: CellIR[], height: number): TIR['rows'] => {
  const lone = (c: CellIR): TIR | null => {
    const real = c.children.filter((k) => !(k.kind === 'p' && isEmptyP(k)));
    if (painted(c) || real.length !== 1 || real[0].kind !== 't') return null;
    const t = real[0];
    if (t.rows.length !== 1 || t.rows[0].cells.length !== 1 || !t.rows[0].cells[0].fill || t.rows[0].cells[0].backdrop) return null;
    return t;
  };
  const idx = cells.findIndex((c) => lone(c));
  if (idx < 0 || cells.filter((c) => lone(c)).length > 1) return [{ height, cells }];
  const col = cells[idx];
  const badge = lone(col)!;
  const bh = badge.rows[0].height ?? 0;
  const inner = badge.rows[0].cells[0];
  const texts = allParagraphs(inner.children).filter((p) => p.numbering || p.runs.some((r) => r.kind === 'text' && r.text.trim()));
  const lead = col.children[0];
  if (!bh || texts.length !== 1 || height - bh < 2 || (lead?.kind === 'p' && lead.spacer !== undefined && lead.spacer >= 1)) return [{ height, cells }];
  // Folga: o Word desenha o número mais largo que o Chromium ("7.1.1" cortava).
  const next = cells[idx + 1];
  const borrow = next && !painted(next) && (next.margins?.[3] ?? 0) >= 10 ? 6 : 0;
  const leftPad = (col.margins?.[3] ?? 0) + badge.indent;
  const w = badge.width + borrow;
  const number: PIR = {
    ...texts[0],
    shade: inner.fill,
    align: 'center',
    // Sombreamento ocupa o recuo interno: a largura do selo é a da célula.
    indentLeft: 0,
    indentRight: 0,
    spaceBefore: 0,
    spaceAfter: 0,
    line: { value: tw(bh), rule: 'exact' },
  };
  const out = [...cells];
  out[idx] = { width: leftPad + w, margins: [0, 0, 0, leftPad], vAlign: 'top', children: [number] };
  // O que a célula do selo ganhou/perdeu sai/entra na margem esquerda do texto ao lado.
  const rest = col.width - (leftPad + w);
  if (next) {
    const m = next.margins ?? [0, 0, 0, 0];
    next.margins = [m[0], m[1], m[2], Math.max(0, m[3] + rest)];
    next.width += rest;
  } else out[idx].width = col.width;
  return [{ height, cells: out }];
};

/** Círculo pequeno só com ícone (a casinha do "Voltar ao menu"): vai como uma imagem redonda. */
const iconDisc = (n: LayoutNode): boolean =>
  smallRoundArt(n) || ((n.k === 'box' || n.k === 'shape') && !hasText(n) && roundish(n) && n.box.w <= 64 && Math.abs(n.box.w - n.box.h) <= 0.15 * n.box.w);

const renderItem = async (n: LayoutNode, region: Box, ctx: Ctx): Promise<OutIR[]> => {
  if (smallRoundArt(n)) return renderItem({ k: 'raster', id: n.id, box: n.box, abs: n.abs } as LayoutNode, region, ctx);
  if (complexRoot(n)) return renderComplex(n, region, ctx);
  // Círculo pequeno só com ícone (contorno redondo): imagem redonda — célula
  // de tabela não arredonda e saía um quadrado.
  if (iconDisc(n)) {
    return renderItem({ k: 'raster', id: n.id, box: n.box, abs: n.abs } as LayoutNode, region, ctx);
  }
  if (n.k === 'box' && rowFlex(n) && !decorated(n)) return [await renderColumns([...n.kids].sort((a, b) => a.box.x - b.box.x).map((k) => [k]), region, ctx, [])];
  if (n.k === 'text') {
    if (decorated(n)) return [await decoratedCell(n, [n], region, ctx)];
    return textToParagraphs(n, region, ctx);
  }
  if (n.k === 'img' || n.k === 'raster') {
    const image = n.k === 'img' ? await ctx.assets.image(n.src, n.box.w, n.box.h) : await ctx.assets.raster(n.id, n.box);
    if (!image) return [];
    // SVG com proporção diferente da caixa: o desenho encolhe centralizado, como no navegador.
    let box = n.box;
    if (image.svg && image.aspect && Math.abs(image.aspect - box.w / box.h) > 0.02) {
      const w = Math.min(box.w, box.h * image.aspect);
      const h = w / image.aspect;
      box = { x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h };
    }
    const offset = box.x - region.x;
    const centered = Math.abs(offset + box.w / 2 - region.w / 2) < 2 && offset > 1;
    return [
      {
        kind: 'p',
        runs: [{ kind: 'img', image, w: box.w, h: box.h }],
        align: centered ? 'center' : 'left',
        indentLeft: centered ? 0 : Math.max(0, offset),
        spaceBefore: box.y - n.box.y > 0.5 ? box.y - n.box.y : undefined,
        // "Pelo menos": linha exata do tamanho da imagem o Word corta o topo
        // dela. Marca de parágrafo mínima: sem a folga da fonte embaixo.
        line: { value: tw(box.h), rule: 'atLeast' },
        tiny: true,
      },
    ];
  }
  if (n.k === 'shape') {
    // Forma sólida sem conteúdo (barra, quadrado): célula pintada no tamanho dela.
    return [
      {
        kind: 't',
        width: n.box.w,
        indent: Math.max(0, n.box.x - region.x),
        rows: [{ height: n.box.h, cells: [{ width: n.box.w, ...(await paintOf(n as Decorated, [0, 0, 0, 0], ctx)), children: [spacer(1)] }] }],
      },
    ];
  }
  if (decorated(n)) return [await decoratedCell(n, n.kids, region, ctx)];
  return renderRegion(n.kids, n.box, ctx);
};

/**
 * O conteúdo enche a caixa até o espaço interno de baixo (sem sobra de
 * altura mínima, sem centralizar numa caixa mais alta): no Word a linha pode
 * ficar sem altura definida — o tamanho sai do próprio conteúdo.
 */
const naturalHeight = (n: Extract<LayoutNode, { k: 'box' | 'text' }>, pad: [number, number, number, number]): boolean => {
  if (n.k === 'text') return !n.middle && bottom(n.box) - pad[2] - inkBottom(n) <= 3;
  const flow = n.kids.filter((k) => !k.abs);
  return Boolean(flow.length) && bottom(n.box) - pad[2] - contentBottom(flow) <= 3;
};

/** Pé da última linha do texto (a caixa pode ser mais alta: texto centralizado num card esticado). */
const inkBottom = (n: Extract<LayoutNode, { k: 'text' }>): number => {
  const lineOf = (p: (typeof n.paras)[number]) => p.lineHeight ?? p.fontSize * 1.2;
  // Parágrafos vazios no fim (sem linha medida) ainda ocupam uma linha cada.
  let tail = 0;
  for (let i = n.paras.length - 1; i >= 0; i--) {
    const p = n.paras[i];
    if (p.last) return Math.min(bottom(n.box), p.last + lineOf(p) / 2 + tail);
    tail += lineOf(p);
  }
  // Nada medido: na dúvida, a altura do Studio fica.
  return -Infinity;
};

/** Até onde vai o conteúdo de verdade (texto pela última linha; caixa decorada pela própria caixa). */
const contentBottom = (nodes: LayoutNode[]): number => {
  // Divisória fina no pé (vira borda do parágrafo, sem o vão até ela) não sustenta a altura.
  const ls = leaves(nodes).filter((l) => !(l.k === 'shape' && l.box.h <= 3));
  // Imagem no pé: o Word a desenha na proporção dela, não na caixa (SVG 2:1
  // numa caixa quadrada fica mais baixo) — a altura do Studio fica.
  const items = ls.length ? ls : nodes;
  const ends = items.map((l) => (l.k === 'text' ? inkBottom(l) + (l.pad?.[2] ?? 0) : bottom(l.box)));
  const low = Math.max(...ends);
  const lowest = items[ends.indexOf(low)];
  return lowest && (lowest.k === 'img' || lowest.k === 'raster') ? -Infinity : low;
};

/** Caixa com fundo/borda/padding → tabela de uma célula. */
const decoratedCell = async (n: Extract<LayoutNode, { k: 'box' | 'text' }>, kids: LayoutNode[], region: Box, ctx: Ctx): Promise<TIR> => {
  const pad = n.k === 'box' ? cellPadding(n.box, n.pad ?? [0, 0, 0, 0], kids) : n.pad ?? [0, 0, 0, 0];
  const inner = { x: n.box.x + pad[3], y: n.box.y + pad[0], w: n.box.w - pad[1] - pad[3], h: n.box.h - pad[0] - pad[2] };
  const children =
    n.k === 'text'
      ? textToParagraphs({ ...n, box: { ...n.box, x: inner.x, w: inner.w } }, inner, ctx)
      : await renderRegion(kids, inner, ctx);
  const layout = n.k === 'box' ? n.layout : null;
  const paint = await paintOf(n as Decorated, pad, ctx);
  const natural = naturalHeight(n, pad);
  // Caixa pintada cujo conteúdo é só uma linha de colunas (o selo "1" + o
  // título da cláusula): a tabela de dentro vira A tabela — 1 linha, uma
  // célula por elemento — e o fundo da caixa vai pras células sem cor própria.
  const real = children.filter((k) => !(k.kind === 'p' && isEmptyP(k)));
  const only = real.length === 1 && real[0].kind === 't' && real[0].rows.length === 1 ? real[0] : null;
  if (only && paint.fill && !paint.backdrop && !paint.borders && !(paint.round && roundable({ width: n.box.w, children }))) {
    const cells = only.rows[0].cells.map((c) => ({ ...c, fill: c.fill ?? (c.backdrop ? undefined : paint.fill) }));
    padRow(cells, pad[3] + only.indent, 'left', paint.fill);
    padRow(cells, n.box.w - pad[3] - only.indent - only.width, 'right', paint.fill);
    // Faixas das pontas que viraram célula vazia também levam o fundo.
    for (const c of cells) if (!c.fill && !c.backdrop && !c.children.length) c.fill = paint.fill;
    // Vão antes da linha (texto no meio de uma faixa sem padding, do Figma)
    // vira margem de cima — sem isso o texto subia pro topo. O de baixo já
    // está na altura da linha (somar de novo esticava o card).
    const at = children.indexOf(only);
    const before = children.slice(0, at).reduce((a, k) => a + (k.kind === 'p' && k.spacer !== undefined ? k.spacer : 0), 0);
    // Card com pintura própria (branco, arredondado) dentro da faixa: o
    // respiro da faixa vira linha da cor dela em cima e embaixo — somado à
    // margem, o card crescia e engolia o azul (os cards da CAIXA).
    const top = pad[0] + before;
    const bottom = pad[2];
    const ownPaint = cells.some((c) => c.round || (c.fill && c.fill !== paint.fill));
    if (ownPaint && (top >= 1 || bottom >= 1)) {
      const band = (h: number): TIRRow => ({ height: h, exact: true, cells: [{ width: n.box.w, fill: paint.fill, children: [] }] });
      return {
        kind: 't',
        width: n.box.w,
        indent: n.box.x - region.x,
        rows: [...(top >= 1 ? [band(top)] : []), { height: n.box.h - top - bottom, cells, fit: natural && only.rows[0].fit }, ...(bottom >= 1 ? [band(bottom)] : [])],
      };
    }
    for (const c of cells) {
      const m = c.margins ?? [0, 0, 0, 0];
      c.margins = [m[0] + top, m[1], m[2] + bottom, m[3]];
    }
    return { kind: 't', width: n.box.w, indent: n.box.x - region.x, rows: [{ height: n.box.h, cells, fit: natural && only.rows[0].fit }] };
  }
  return {
    kind: 't',
    width: n.box.w,
    indent: n.box.x - region.x,
    rows: [
      {
        height: n.box.h,
        fit: natural,
        cells: [
          {
            width: n.box.w,
            ...paint,
            margins: [pad[0], pad[1], pad[2], pad[3]],
            // Centro vertical: em flex de linha é align-items; em coluna, justify-content.
            vAlign: layout && (/column/.test(layout.dir) ? layout.justify === 'center' : /flex|grid/.test(layout.display) && layout.alignItems === 'center') ? 'center' : 'top',
            children: children.length ? children : [{ kind: 'p', runs: [] }],
          },
        ],
      },
    ],
  };
};

/**
 * Bloco com peças soltas (posição absoluta: a bola com a seta entre dois
 * cards, a linha do tempo com barra de progresso) não se fatia em tabela sem
 * deslocar. Guia da Lex pra "estrutura muito complexa": o visual vai como uma
 * imagem só, atrás, e o texto fica editável por cima, em tabela, no lugar.
 */

/**
 * Composição livre do Figma (peças soltas) montada como UMA tabela, no
 * padrão da equipe: cada texto e cada ícone na sua célula, retângulos e
 * barras como preenchimento das células, contornos como bordas, linhas finas
 * como borda de baixo. Os cortes da grade saem das bordas esquerda/superior
 * das peças (e dos quatro lados dos retângulos); cada peça ocupa as células
 * até o próximo corte, mesclando. Cantos arredondados viram retos.
 * Devolve null quando não dá (peças de conteúdo sobrepostas, imagem de
 * fundo, grade grande demais) — aí vai a composição em imagem.
 */
type GContent = { node: LayoutNode; box: Box; span: Box; center: boolean; round?: boolean; card?: boolean };
type GRect = { box: Box; fill?: string; border?: CellIR['borders']; z: number };
const gridCompose = async (tree: LayoutNode, region: Box, ctx: Ctx): Promise<OutIR[] | null> => {
  const contents: GContent[] = [];
  const rects: GRect[] = [];
  const lines: { box: Box; color: string }[] = [];
  let z = 0;
  let fail = false;
  // Caixa montada pelo gerador (`nested`: nestShapes, renderRegion, blocos
  // emendados) só existe na árvore: no DOM os ícones
  // são irmãos dela e a captura pelo id os esconderia. Com ela na composição,
  // gradiente fica como cor (o de sempre) em vez de desistir da grade.
  const synthetic = everyNode(tree).some((k) => (k as { nested?: boolean }).nested);
  const walk = (n: LayoutNode): void => {
    if (fail) return;
    if (n.k === 'text' || n.k === 'img' || n.k === 'raster') {
      contents.push({ node: n, box: n.box, span: n.box, center: false });
      return;
    }
    if (n.k === 'shape') {
      const fill = (n as { fill?: string }).fill;
      if (isLine(n)) lines.push({ box: n.box, color: fill ?? '000000' });
      // Gradiente/sombra (o brilho laranja no canto do card escuro): o Word
      // não pinta — virava célula de cor lisa. Vai capturado como arte.
      else if (n.bgImage || (n.paint && !synthetic)) fail = true;
      else rects.push({ box: n.box, fill, border: n.border as CellIR['borders'], z: z++ });
      return;
    }
    if (n.k !== 'box') return;
    // Gradiente/sombra numa caixa também (com ou sem cor de reserva): na
    // grade virava cor lisa.
    // Fundo que veio de forma (nestShapes) só existe na árvore — no DOM os
    // ícones são irmãos dele, e a captura pelo id os esconderia: fica a cor.
    if (n.bgImage || (n.paint && !(n.fill && synthetic))) {
      fail = true;
      return;
    }
    // Círculo pequeno com ícone ou texto curto ("até", "+"): imagem redonda
    // na sua célula — célula de tabela não arredonda.
    const round = (k: LayoutNode) =>
      (k.k === 'shape' || k.k === 'box') && (k.radius ?? 0) >= 0.45 * Math.min(k.box.w, k.box.h) && Boolean((k as { fill?: string }).fill || (k as { border?: object }).border);
    const shortText = everyNode(n).filter((k) => k.k === 'text').reduce((a, k) => a + (k.k === 'text' ? k.paras.reduce((b, p) => b + p.runs.reduce((c, r) => c + (r.t?.length ?? 0), 0), 0) : 0), 0) <= 6;
    const squarish = Math.abs(n.box.w - n.box.h) <= 0.15 * Math.max(n.box.w, n.box.h);
    // Selinho (quadrado/círculo de até 28px com ícone: o "X" e o check das
    // listas): imagem do tamanho exato — célula colorida com ícone dentro
    // ficava maior que o selo e o ícone escorregava.
    const fills = (k: LayoutNode) => (k.k === 'shape' || k.k === 'box') && Boolean((k as { fill?: string }).fill) && k.box.w * k.box.h >= 0.8 * n.box.w * n.box.h;
    const badge = !hasText(n) && squarish && n.box.w <= 28 && (fills(n) || n.kids.some(fills)) && everyNode(n).some((k) => k.k === 'img' || k.k === 'raster');
    const circle = shortText && squarish && n.box.w <= 64 && (round(n) || n.kids.some((k) => round(k) && k.box.w * k.box.h >= 0.8 * n.box.w * n.box.h));
    if (badge || circle) {
      contents.push({ node: { k: 'raster', id: n.id, box: n.box, abs: n.abs } as LayoutNode, box: n.box, span: n.box, center: false, round: circle && !badge });
      return;
    }
    if (n !== tree && smallRoundArt(n)) {
      contents.push({ node: { k: 'raster', id: n.id, box: n.box, abs: n.abs } as LayoutNode, box: n.box, span: n.box, center: false });
      return;
    }
    // Desenho feito de imagens sobrepostas (pino + ícone dentro): uma
    // imagem só, na sua célula.
    if (!hasText(n) && !decorated(n)) {
      const imgs = everyNode(n).filter((k) => k.k === 'img' || k.k === 'raster');
      if (imgs.length >= 2 && imgs.some((a, i) => imgs.some((b, j) => j > i && overlaps(a.box, b.box)))) {
        contents.push({ node: { k: 'raster', id: n.id, box: n.box, abs: n.abs } as LayoutNode, box: n.box, span: n.box, center: false });
        return;
      }
    }
    // Card só com texto (fundo/borda + título e subtítulo): UMA célula, com o
    // fundo e a borda dele — não uma célula por linha de texto.
    const onlyText = (k: LayoutNode): boolean => k.k === 'text' || (k.k === 'box' && !decorated(k) && !k.bgImage && k.kids.every(onlyText));
    if (decorated(n) && !n.paint && n.kids.length && n.kids.every(onlyText)) {
      contents.push({ node: n, box: n.box, span: n.box, center: false, card: true });
      return;
    }
    if (decorated(n)) rects.push({ box: n.box, fill: n.fill, border: n.border as CellIR['borders'], z: z++ });
    n.kids.forEach(walk);
  };
  walk(tree);
  if (fail || !contents.length) return null;

  // Área: tudo que desenha, sem passar da largura da região.
  const all = [...contents.map((c) => c.box), ...rects.map((r) => r.box), ...lines.map((l) => l.box)];
  const L = Math.max(region.x, Math.min(...all.map((b) => b.x)));
  const T = Math.min(...all.map((b) => b.y));
  const R = Math.min(right(region), Math.max(...all.map(right)));
  const B = Math.max(...all.map(bottom));
  const clampX = (x: number) => Math.max(L, Math.min(R, x));

  // Texto ocupa até onde as linhas terminam (a caixa pode ter a largura do
  // card, por baixo do ícone no canto).
  for (const c of contents) {
    if (c.node.k !== 'text' || !c.node.inkRight) continue;
    const w = Math.min(c.box.w, c.node.inkRight - c.box.x + 2);
    if (w > 4) c.span = { ...c.span, w };
  }
  // Textos empilhados cujas caixas se encostam (entrelinha apertada do
  // título grande): a de cima termina onde a de baixo começa.
  for (const a of contents) {
    for (const b of contents) {
      if (a === b || a.node.k !== 'text' || b.node.k !== 'text') continue;
      const ov = bottom(a.span) - b.span.y;
      const sideBySide = Math.min(right(a.span), right(b.span)) - Math.max(a.span.x, b.span.x) <= 1.5;
      if (!sideBySide && b.span.y > a.span.y && ov > 0 && ov < 0.4 * Math.min(a.span.h, b.span.h)) a.span = { ...a.span, h: b.span.y - a.span.y };
    }
  }
  // Círculo na divisa de um card ("até" entre "30%" e "80 meses"): coluna
  // própria, o card termina onde o círculo começa.
  for (const r of contents.filter((c) => c.round)) {
    for (const c of contents.filter((k) => k.card)) {
      const ovx = Math.min(right(c.span), right(r.span)) - Math.max(c.span.x, r.span.x);
      const ovy = Math.min(bottom(c.span), bottom(r.span)) - Math.max(c.span.y, r.span.y);
      if (ovx <= 0 || ovy <= 0) continue;
      if (r.span.x + r.span.w / 2 > c.span.x + c.span.w / 2) c.span = { ...c.span, w: r.span.x - c.span.x };
      else c.span = { ...c.span, x: right(r.span), w: right(c.span) - right(r.span) };
      // O círculo ocupa a altura dos cards (centralizado): uma linha só.
      const top = Math.min(r.span.y, c.span.y);
      const low = Math.max(bottom(r.span), bottom(c.span));
      r.span = { ...r.span, y: top, h: low - top };
      r.center = true;
    }
  }
  // Ícone sozinho dentro de um quadrado/círculo: a célula é o quadrado.
  for (const c of contents) {
    if (c.node.k === 'text') continue;
    const owners = rects
      .filter((r) => contains(r.box, c.box) && r.box.w * r.box.h <= 9 * c.box.w * c.box.h)
      .sort((a, b) => a.box.w * a.box.h - b.box.w * b.box.h);
    const owner = owners[0];
    if (owner && !contents.some((o) => o !== c && contains(owner.box, o.box))) {
      c.span = owner.box;
      c.center = true;
    }
  }
  // Ícone no canto que só encosta no topo do texto (card com ícone em cima à
  // direita): o texto começa logo abaixo dele.
  for (const t of contents) {
    if (t.node.k !== 'text') continue;
    for (const o of contents) {
      if (o === t || o.node.k === 'text') continue;
      const ovx = Math.min(right(o.span), right(t.span)) - Math.max(o.span.x, t.span.x);
      const ovy = bottom(o.span) - t.span.y;
      if (ovx > 1.5 && o.span.y < t.span.y && ovy > 0 && ovy < 0.35 * t.span.h) t.span = { ...t.span, y: bottom(o.span), h: t.span.h - ovy };
    }
  }
  // Conteúdo sobreposto: não cabe em grade.
  for (let i = 0; i < contents.length; i++) {
    for (let j = i + 1; j < contents.length; j++) {
      const a = contents[i].span;
      const b = contents[j].span;
      if (Math.min(right(a), right(b)) - Math.max(a.x, b.x) > 1.5 && Math.min(bottom(a), bottom(b)) - Math.max(a.y, b.y) > 1.5) return null;
    }
  }

  const snap = (vals: number[]) => {
    const out: number[] = [];
    for (const v of vals.filter(Number.isFinite).sort((a, b) => a - b)) if (!out.length || v - out[out.length - 1] > 1.5) out.push(v);
    return out;
  };
  // Card pintado termina onde termina: sem a borda direita dele, a célula
  // (e a cor) ia até a próxima coluna — a etiqueta "17 COBERTURAS" da AKAD
  // atravessava a página até a ilustração.
  const cardEdges = contents.filter((c) => c.card && (c.node as { fill?: string }).fill).map((c) => clampX(right(c.span)));
  const xs = snap([L, R, ...contents.map((c) => clampX(c.span.x)), ...cardEdges, ...rects.flatMap((r) => [clampX(r.box.x), clampX(right(r.box))])]);
  const ys = snap([T, B, ...contents.map((c) => c.span.y), ...rects.flatMap((r) => [r.box.y, bottom(r.box)]), ...lines.map((l) => l.box.y)]);
  if (xs.length - 1 > 30 || ys.length - 1 > 60) return null;
  const idx = (cuts: number[], v: number) => cuts.reduce((best, c, i) => (Math.abs(c - v) < Math.abs(cuts[best] - v) ? i : best), 0);
  const upTo = (cuts: number[], v: number) => {
    const i = cuts.findIndex((c) => c >= v - 1.5);
    return i < 0 ? cuts.length - 1 : i;
  };
  const nc = xs.length - 1;
  const nr = ys.length - 1;
  const occ: number[][] = Array.from({ length: nr }, () => Array(nc).fill(-1));
  const spans = contents.map((c) => {
    const c0 = idx(xs, clampX(c.span.x));
    const r0 = idx(ys, c.span.y);
    const c1 = Math.max(c0 + 1, upTo(xs, clampX(right(c.span))));
    const r1 = Math.max(r0 + 1, upTo(ys, bottom(c.span)));
    return { c0, c1, r0, r1 };
  });
  // Texto de uma linha avança pelas colunas livres ao lado até ter folga (o
  // Word desenha um pouco mais largo e quebraria "O QUE NÃO É ACEITO…").
  let extendR = 0;
  const taken = (r: number, c: number) => spans.some((o) => r >= o.r0 && r < o.r1 && c >= o.c0 && c < o.c1);
  spans.forEach((sp, k) => {
    const n = contents[k].node;
    if (n.k !== 'text' || !isOneLine(n)) return;
    const want = n.box.w * 1.12 + 6;
    while (sp.c1 < nc && xs[sp.c1] - xs[sp.c0] < want) {
      let free = true;
      for (let r = sp.r0; r < sp.r1; r++) if (taken(r, sp.c1)) free = false;
      if (!free) break;
      sp.c1++;
    }
    // Encostado na margem: a tabela avança até 24px na margem direita.
    if (sp.c1 === nc) extendR = Math.max(extendR, Math.min(24, want - (xs[nc] - xs[sp.c0])));
  });
  if (extendR > 0) xs[nc] += extendR;
  // Se o próximo corte ficou ocupado (conteúdo encostado), encolhe até ele.
  for (const [k, sp] of spans.entries()) {
    for (let r = sp.r0; r < sp.r1; r++) {
      for (let c = sp.c0; c < sp.c1; c++) {
        if (occ[r][c] !== -1) return null;
        occ[r][c] = k;
      }
    }
  }
  const fillAt = (x: number, y: number) => {
    let best: GRect | null = null;
    for (const r of rects) if (r.fill && x >= r.box.x - 0.5 && x <= right(r.box) + 0.5 && y >= r.box.y - 0.5 && y <= bottom(r.box) + 0.5 && (!best || r.z > best.z)) best = r;
    return best?.fill;
  };
  const bordersFor = (x0: number, x1: number, y0: number, y1: number): CellIR['borders'] => {
    const b: NonNullable<CellIR['borders']> = {};
    const cx = (x0 + x1) / 2;
    const cy = (y0 + y1) / 2;
    for (const r of rects) {
      if (!r.border || cx < r.box.x || cx > right(r.box) || cy < r.box.y || cy > bottom(r.box)) continue;
      if (r.border.top && Math.abs(y0 - r.box.y) < 1.5) b.top = r.border.top;
      if (r.border.bottom && Math.abs(y1 - bottom(r.box)) < 1.5) b.bottom = r.border.bottom;
      if (r.border.left && Math.abs(x0 - clampX(r.box.x)) < 1.5) b.left = r.border.left;
      if (r.border.right && Math.abs(x1 - clampX(right(r.box))) < 1.5) b.right = r.border.right;
    }
    for (const l of lines) {
      if (Math.abs(y1 - l.box.y) < 2.5 && cx >= l.box.x - 1 && cx <= right(l.box) + 1) b.bottom = { w: Math.max(0.5, l.box.h), color: l.color };
    }
    return Object.keys(b).length ? b : undefined;
  };

  const rows: TIR['rows'] = [];
  for (let r = 0; r < nr; r++) {
    const cells: CellIR[] = [];
    const y0 = ys[r];
    const y1 = ys[r + 1];
    for (let c = 0; c < nc; ) {
      const k = occ[r][c];
      if (k >= 0) {
        const sp = spans[k];
        const x0 = xs[sp.c0];
        const x1 = xs[sp.c1];
        const width = x1 - x0;
        const cont = contents[k];
        // Fundo da célula: o retângulo que contém a peça inteira (a barra fina
        // atrás de um "+" redondo não pinta a célula dele de cinza).
        const fill = cont.center
          ? fillAt(cont.span.x + cont.span.w / 2, cont.span.y + cont.span.h / 2)
          : rects.filter((q) => q.fill && contains(q.box, cont.span)).sort((a, b) => b.z - a.z)[0]?.fill;
        const borders = bordersFor(x0, x1, ys[sp.r0], ys[sp.r1]);
        if (r === sp.r0) {
          const cellBox = { x: x0, y: ys[sp.r0], w: width, h: ys[sp.r1] - ys[sp.r0] };
          let children: OutIR[];
          if (cont.card && cont.node.k === 'box') {
            const card = cont.node;
            const pad = cellPadding(card.box, card.pad ?? [0, 0, 0, 0], card.kids);
            const inner = { x: card.box.x + pad[3], y: card.box.y + pad[0], w: card.box.w - pad[1] - pad[3], h: card.box.h - pad[0] - pad[2] };
            const kids = await renderRegion(card.kids, inner, ctx);
            const lay = card.layout;
            cells.push({
              width,
              fill: card.fill,
              borders: { ...bordersFor(x0, x1, ys[sp.r0], ys[sp.r1]), ...(card.border as CellIR['borders']) },
              margins: [pad[0], Math.max(0, pad[1] + (x1 - right(card.box))), pad[2], Math.max(0, pad[3] + (card.box.x - x0))],
              vmerge: sp.r1 - sp.r0 > 1 ? 'restart' : undefined,
              vAlign: lay && (/column/.test(lay.dir) ? lay.justify === 'center' : /flex|grid/.test(lay.display) && lay.alignItems === 'center') ? 'center' : 'top',
              children: kids.length ? kids : [{ kind: 'p', runs: [] }],
            });
            c = sp.c1;
            continue;
          }
          if (cont.node.k === 'text') {
            children = textToParagraphs(cont.node, cellBox, ctx);
          } else {
            children = await renderItem(cont.node, cellBox, ctx);
            for (const p of children) if (p.kind === 'p' && cont.center) { p.align = 'center'; p.indentLeft = 0; p.spaceBefore = undefined; }
          }
          const top = Math.max(0, cont.box.y - cellBox.y);
          if (!cont.center && top > 0.5) children = withGap(children, top);
          cells.push({ width, fill, borders, vmerge: sp.r1 - sp.r0 > 1 ? 'restart' : undefined, vAlign: cont.center ? 'center' : 'top', children });
        } else if (cont.card && cont.node.k === 'box') {
          const cb = (cont.node.border ?? {}) as NonNullable<CellIR['borders']>;
          const last = r === sp.r1 - 1;
          cells.push({ width, fill: cont.node.fill, borders: { left: cb.left, right: cb.right, ...(last ? { bottom: cb.bottom } : {}) }, vmerge: 'continue', children: [] });
        } else {
          cells.push({ width, fill, borders, vmerge: 'continue', children: [] });
        }
        c = sp.c1;
        continue;
      }
      // Células vazias vizinhas com o mesmo fundo e bordas viram uma só.
      const x0 = xs[c];
      const fill = fillAt((x0 + xs[c + 1]) / 2, (y0 + y1) / 2);
      let c2 = c + 1;
      const key = (cc: number) => JSON.stringify([fillAt((xs[cc] + xs[cc + 1]) / 2, (y0 + y1) / 2), bordersFor(xs[cc], xs[cc + 1], y0, y1)]);
      const k0 = key(c);
      while (c2 < nc && occ[r][c2] === -1 && key(c2) === k0) c2++;
      cells.push({ width: xs[c2] - x0, fill, borders: bordersFor(x0, xs[c2], y0, y1), children: [] });
      c = c2;
    }
    // Linha só de cor/imagem (barra de 8px, borda de quadrado): altura
    // exata — o Word do Windows esticava essas linhas finas. Linha com texto
    // fica "pelo menos" (cresce se alguém digitar).
    const hasRunText = cells.some((c) => allParagraphs(c.children).some((p) => p.runs.some((r) => r.kind === 'text')));
    const startsText = contents.some((cc, k) => cc.node.k === 'text' && spans[k].r0 <= r && spans[k].r1 > r);
    // Texto que começa aqui e segue pelas linhas de baixo (o número grande
    // "25" ao lado do título e da descrição): o Word põe a sobra da célula
    // mesclada na primeira linha dela, não na última — cada item da lista
    // crescia ~6pt e o último ia para a página seguinte. Linha exata quando
    // o que termina nela cabe (com folga) no espaço do Studio; a última
    // linha da mescla segue "pelo menos" e cresce se for preciso.
    const live = contents.map((cc, k) => ({ cc, sp: spans[k] })).filter(({ cc, sp }) => sp.r0 <= r && sp.r1 > r && hasText(cc.node));
    const passesOn = live.some(({ sp }) => sp.r0 === r && sp.r1 - 1 > r) && live.every(({ cc, sp }) => sp.r1 - 1 > r || y1 - bottom(cc.box) >= 1);
    rows.push({ height: y1 - y0, cells, exact: passesOn || (!hasRunText && !startsText) });
  }
  return [{ kind: 't', width: xs[nc] - L, indent: L - region.x, rows }];
};

/**
 * Linhas de uma linha só, uma embaixo da outra, mesmo estilo e mais
 * apertadas que a fonte (título "Guia de / conduta com / terceiros" do Figma,
 * um texto por linha): guarda a distância até a de cima — o Figma às vezes
 * encosta mais que a entrelinha, e é ela que vale entre as linhas.
 */
const stacked = new WeakMap<Para, number>();
const markStacks = (texts: LayoutNode[]) => {
  const ts = texts.filter((t): t is Extract<LayoutNode, { k: 'text' }> => t.k === 'text' && isOneLine(t) && !t.autonumber).sort((a, b) => a.box.y - b.box.y);
  for (let i = 1; i < ts.length; i++) {
    const [a, b] = [ts[i - 1], ts[i]];
    const [pa, pb] = [a.paras[0], b.paras[0]];
    const lh = pb.lineHeight;
    const same = lh && pa.lineHeight === lh && pa.fontSize === pb.fontSize && pa.align === pb.align && Math.min(right(a.box), right(b.box)) > Math.max(a.box.x, b.box.x) && lh < pb.fontSize * 1.1;
    const step = b.box.y - a.box.y;
    if (same && Math.abs(step - lh) <= 0.15 * lh) stacked.set(pb, step);
  }
};

const renderComplex = async (tree: LayoutNode, region: Box, ctx: Ctx): Promise<OutIR[]> => {
  const grid = await gridCompose(tree, region, ctx);
  if (grid) return grid;
  const texts: LayoutNode[] = [];
  const collect = (n: LayoutNode) => (n.k === 'text' ? texts.push(n) : n.k === 'box' ? n.kids.forEach(collect) : undefined);
  collect(tree);
  markStacks(texts);
  // Área de tudo que o bloco desenha — peça solta pode vazar da caixa (a
  // ponta da barra da linha do tempo).
  const all: LayoutNode[] = [];
  const every = (n: LayoutNode) => (all.push(n), n.k === 'box' && n.kids.forEach(every));
  every(tree);
  const u = union(all);
  // Na vertical, a altura que o fluxo usa (o conteúdo, como extent()): a caixa
  // sem pintura do bloco pode ir além e sobrepor o vizinho no Studio — no Word
  // não sobrepõe, e cada linha do Sumário crescia 8px.
  const v = union(leaves([tree]).length ? leaves([tree]) : [tree]);
  const x = Math.max(region.x - 20, Math.floor(u.x));
  const y = Math.floor(v.y);
  const area = { x, y, w: Math.ceil(right(u)) - x, h: Math.ceil(bottom(v)) - y };
  // A captura vai até onde o desenho vai (ícone de 80px num título de 22px
  // transborda pro bloco de baixo, como no Studio); a linha da tabela fica
  // com a altura do conteúdo.
  const shot = { ...area, h: Math.max(area.h, Math.ceil(bottom(u)) - y) };
  const seal = await sealOf([tree], shot, region, ctx);
  if (seal) return [seal];
  const image = await ctx.assets.backdrop(tree.id, shot);
  // Sem a captura: só o texto (o bloco inteiro voltaria pra cá — laço sem fim
  // até estourar a memória).
  if (!image) return texts.length ? renderRegion(texts, region, ctx) : [];
  // Sem texto por cima e cabendo na largura (ícones e barra da linha do
  // tempo): imagem na linha do texto, não flutuante — anda com o conteúdo.
  if (!texts.length && shot.x >= region.x - 8 && right(shot) <= right(region) + 8) {
    const w = Math.min(shot.w, region.w);
    const h = shot.h * (w / shot.w);
    return [{ kind: 'p', runs: [{ kind: 'img', image, w, h }], indentLeft: Math.max(0, shot.x - region.x), line: { value: tw(h), rule: 'atLeast' }, tiny: true }];
  }
  // Colunas primeiro: cada coluna de texto flui sozinha — fatiar por linhas
  // amarrava a altura de uma coluna na outra e desalinhava do desenho.
  // Texto em cima do desenho? Se não (rótulos embaixo dos ícones da linha do
  // tempo), a arte vai na frente: atrás, o sombreamento de uma célula em volta
  // (quadro branco) a cobriria. A captura é transparente fora do desenho.
  // Arte = tudo que pinta: imagens, formas e caixas com fundo/borda (o card
  // colorido do "30%" — com a arte na frente, o texto sumia embaixo dela).
  const art = all.filter((n) => n.k === 'img' || n.k === 'raster' || n.k === 'shape' || (n.k === 'box' && (decorated(n) || Boolean(n.bgImage))));
  const textOverArt = texts.some((t) => art.some((a) => overlaps(t.box, a.box)));
  // A tabela fica no lugar do fluxo; o desenho que vaza pros lados (a bola
  // entre dois cards, numa coluna de 24px) vai deslocado na âncora — tabela
  // não passa da célula, imagem flutuante passa.
  const tx = Math.max(area.x, region.x);
  const box = { x: tx, y: area.y, w: Math.max(1, Math.min(right(area), right(region)) - tx), h: area.h };
  const cols = bands(texts, 'x');
  const children = !texts.length ? [] : cols.length > 1 ? withGap([await renderColumns(cols, box, ctx, [])], union(texts).y - box.y) : await renderRegion(texts, box, ctx);
  // Texto em cima da captura: linha fixa, senão ele anda no Word do Mac (frozenLine).
  if (textOverArt) freezeLines(children, true);
  return [
    {
      kind: 't',
      width: box.w,
      indent: box.x - region.x,
      rows: [{ height: box.h, cells: [{ width: box.w, backdrop: { image, w: shot.w, h: shot.h, x: area.x - box.x, front: !texts.length || !textOverArt, center: !texts.length }, children: children.length ? children : [{ kind: 'p', runs: [] }] }] }],
    },
  ];
};

// ---------------------------------------------------------------------------
// IR → docx
// ---------------------------------------------------------------------------

const runProps = (run: Run, face: Face | null) => ({
  font: face?.family ?? run.font,
  bold: face ? face.bold : run.weight >= 600,
  italics: face ? face.italic : run.italic,
  size: halfPt(run.size),
  color: run.color,
  allCaps: run.caps || undefined,
  underline: run.underline ? {} : undefined,
  strike: run.strike || undefined,
  characterSpacing: run.letterSpacing ? Math.round(run.letterSpacing * 15) : undefined,
  superScript: run.verticalAlign === 'super' || undefined,
  subScript: run.verticalAlign === 'sub' || undefined,
  // Sombra do texto: a lib docx não tem w14:shadow — vai como estilo-marcador
  // que o index.ts troca pelo efeito de verdade.
  style: run.shadow ? shadowMark(run.shadow) : undefined,
});

/** Marcador da sombra: distância e direção em EMU / 60000 avos de grau, desfoque, cor, transparência %. */
const shadowMark = (s: NonNullable<Run['shadow']>) => {
  const dist = Math.round(Math.hypot(s.x, s.y) * 9525);
  const dir = Math.round((((Math.atan2(s.y, s.x) * 180) / Math.PI + 360) % 360) * 60000);
  return `LexShadow-${dist}-${dir}-${Math.round(s.blur * 9525)}-${s.color}-${Math.round((1 - s.alpha) * 100)}`;
};

/**
 * Indicador oculto ("_" na frente: fica fora da lista "Indicadores" do Word),
 * só no título do bloco que é destino de algum link.
 */
const bookmarkName = (blockId: string) => `_Toc${blockId.replace(/-/g, '').slice(0, 30)}`;
/** Blocos que ganharam indicador — link pra qualquer outro vira texto comum (sem link quebrado). */
let linkTargets = new Set<string>();

const toRuns = (p: PIR): ParagraphChild[] =>
  p.runs.flatMap((r): ParagraphChild[] => {
    if (r.kind === 'br') return [new TextRun({ break: 1 })];
    if (r.kind === 'tab') return [new TextRun({ children: [new Tab()] })];
    if (r.kind === 'img') {
      const size = { width: Math.round(r.w), height: Math.round(r.h) };
      return [
        r.image.svg
          ? new ImageRun({ type: 'svg', data: r.image.svg, transformation: size, fallback: { type: r.image.type, data: r.image.data } } as never)
          : new ImageRun({ type: r.image.type, data: r.image.data, transformation: size } as never),
      ];
    }
    const text = r.run.lower ? r.text.toLowerCase() : r.text;
    const run = new TextRun({ text, ...runProps(r.run, r.face), ...(r.spacing !== undefined ? { characterSpacing: r.spacing } : {}) });
    if (r.run.link) {
      if (/^https?:|^mailto:/.test(r.run.link)) return [new ExternalHyperlink({ link: r.run.link, children: [run] })];
      if (!linkTargets.has(r.run.link)) return [run];
      return [new InternalHyperlink({ anchor: bookmarkName(r.run.link), children: [run] })];
    }
    return [run];
  });

/** Altura em px da linha Simples de uma fonte de 1 meio-ponto no corpo (medida da fonte do Normal). */
let simpleRatio = 1.2;
/** Tamanho da fonte do Normal (meio-ponto). */
let bodyHalf = 20;
/** Parágrafo sem texto: meio-ponto da fonte cuja linha Simples dá a altura pedida. */
const structural = (p: PIR): number | undefined => {
  if (p.runs.some((r) => r.kind === 'text') || p.numbering) return undefined;
  if (p.tiny) return 2;
  if (p.grow) return p.grow;
  if (!p.line || p.line.rule === 'auto') return undefined;
  const px = p.line.value / 15;
  return Math.max(2, Math.min(144, Math.round((px / simpleRatio) * 1.5)));
};

/**
 * Capa (arte no cabeçalho, texto por cima): a linha "automática" vira fixa,
 * com a altura que a Simples do Windows daria. O Word do Mac mede a Simples
 * por outra métrica da fonte (Work Sans 1,17 × 1,45) e o texto subia em
 * relação à arte, até ~60px no pé da página. Fixa, a capa sai igual nos
 * dois; o resto do documento segue em Simples/Múltiplos (padrão da equipe).
 */
const frozenLine = (p: PIR): number | null => {
  // Vão (parágrafo sem texto com a altura pedida): a altura é ela mesma.
  if (!p.runs.length && p.line && p.line.rule !== 'auto') return p.line.value / 15;
  // Várias linhas (ou Simples): a entrelinha do Studio — o fator da
  // Múltiplos para em 0,8 e o título apertado ficava mais alto que lá.
  if (p.studio && p.runs.some((r) => r.kind === 'text') && p.line?.rule === 'auto') {
    // Várias linhas com um trecho bem maior (destaque de 48px num texto de
    // 16px): a linha do Studio cresce só ali — a fixa cortaria. Fica automática.
    const sizes = p.runs.flatMap((r) => (r.kind === 'text' ? [halfPt(r.run.size)] : []));
    if (Math.max(...sizes) > 1.15 * Math.min(...sizes)) return null;
    // Entrelinha do Studio bem menor que a letra (o parágrafo é de 16px e o
    // texto todo de 48px): a fixa cortaria.
    if (p.studio < (0.75 * Math.max(...sizes)) / 1.5) return null;
    return p.studio;
  }
  let natural = 0;
  for (const r of p.runs) {
    if (r.kind === 'text') natural = Math.max(natural, (r.face?.lineHeight ?? simpleRatio) * (halfPt(r.run.size) / 1.5));
    else if (r.kind === 'img') natural = Math.max(natural, r.h);
  }
  if (p.mark) natural = Math.max(natural, (p.mark.face?.lineHeight ?? simpleRatio) * (halfPt(p.mark.run.size) / 1.5));
  // Sem texto: a fonte da marca (structural) ou, sem ela, a do Normal.
  if (!natural) natural = ((structural(p) ?? bodyHalf) / 1.5) * simpleRatio;
  // Só a automática tem fator; as outras regras saem como Simples (toParagraph).
  return (natural * (p.line?.rule === 'auto' ? p.line.value : 240)) / 240;
};

/** Tabela da capa (os parágrafos dela têm entrelinha fixa). */
const frozenTable = (t: TIR): boolean => t.rows.some((r) => r.cells.some((c) => c.children.some((k) => k.kind === 'p' ? k.frozen : frozenTable(k))));

/** Marca os parágrafos (também os de dentro das tabelas) com entrelinha fixa. */
const freezeLines = (items: OutIR[], inCell: boolean): void => {
  for (const item of items) {
    if (item.kind === 'p') {
      item.frozen = true;
      keepStudioLines(item, inCell);
    } else for (const row of item.rows) for (const cell of row.cells) freezeLines(cell.children, true);
  }
};

/**
 * Texto de várias linhas na capa (ou sobre arte): as linhas do Studio, com
 * quebra manual, e uma folga de largura. Com a entrelinha fixa, uma linha a
 * mais no Word empurra tudo que vem depois — "Campinas, 28 de julho" quebrou
 * no meio da palavra e o pé da capa foi para outra página (doc f55ee9fa).
 */
const keepStudioLines = (p: PIR, inCell: boolean): void => {
  // Justificado: o Word estica a linha que termina em quebra manual. Na célula
  // (texto sobre arte) não há folga para dar — sem ela, a linha do Studio que
  // não cabe no Word vira duas ("Checklist rápido", 2f6114e9): fica como era.
  if (inCell || p.align === 'both' || !p.runs.some((r) => r.kind === 'text' && r.run.breaks?.length)) return;
  const out: RunIR[] = [];
  for (const r of p.runs) {
    if (r.kind !== 'text' || !r.run.breaks?.length) {
      out.push(r);
      continue;
    }
    // Os índices são do texto do Studio; o daqui pode ter perdido o marcador
    // ("1. ") ou espaços das pontas.
    const t = r.run.t ?? '';
    const off = t.endsWith(r.text) ? t.length - r.text.length : t.indexOf(r.text);
    if (off < 0) {
      out.push(r);
      continue;
    }
    // Trecho que começa numa linha nova (outro estilo depois da quebra; o
    // índice é o da primeira letra, depois dos espaços). Depois de um <br>
    // não entra outra: seria uma linha em branco.
    const lead = Math.max(0, r.text.search(/\S/));
    const startsLine = r.run.breaks.some((i) => i - off <= lead);
    if (startsLine && out.some((o) => o.kind === 'text') && out[out.length - 1].kind !== 'br') out.push({ kind: 'br' });
    const inner = r.run.breaks.map((i) => i - off).filter((i) => i > lead && i < r.text.length);
    const cuts = [...new Set([0, ...inner, r.text.length])].sort((a, b) => a - b);
    cuts.slice(0, -1).forEach((at, k) => {
      const text = r.text.slice(at, cuts[k + 1]);
      if (k) out.push({ kind: 'br' });
      out.push({ ...r, text: k < cuts.length - 2 ? text.replace(/ +$/, '') : text });
    });
  }
  // Linha que termina em quebra perde o espaço do fim (o trecho antes da quebra entre estilos).
  out.forEach((r, i) => {
    if (r.kind === 'text' && out[i + 1]?.kind === 'br') out[i] = { ...r, text: r.text.replace(/ +$/, '') };
  });
  p.runs = out;
  // Cada linha já é a do Studio: a folga só evita que o Word, com a letra um
  // pouco mais larga, quebre a linha de novo. Do lado que não muda a posição
  // (à esquerda cresce à direita; centralizado, metade de cada lado).
  if (p.align === 'right') p.indentLeft = (p.indentLeft ?? 0) - 16;
  else if (p.align === 'center') {
    p.indentLeft = (p.indentLeft ?? 0) - 8;
    p.indentRight = (p.indentRight ?? 0) - 8;
  } else p.indentRight = (p.indentRight ?? 0) - 16;
};

const toParagraph = (p: PIR): Paragraph => {
  if (p.blank) return new Paragraph({ children: p.bookmark ? [new Bookmark({ id: p.bookmark, children: [] })] : [] });
  const children = p.back === undefined ? toRuns(p) : [new TextRun({ text: '', style: `LexRoundBack-${p.back}` }), ...toRuns(p)];
  const body = p.bookmark ? [new Bookmark({ id: p.bookmark, children })] : children;
  // Dentro da caixa de texto do card arredondado, múltiplo < 1 corta o topo
  // das letras ("14.800" no card branco): vai com a entrelinha fixa.
  // Só linha única (`studio` marca o de várias linhas): a fixa vem do maior
  // trecho da linha; em várias linhas ela é a do Studio e cortaria um trecho maior.
  const tightInRound = roundDepth > 0 && !p.studio && p.line?.rule === 'auto' && p.line.value < 240 && p.runs.some((r) => r.kind === 'text') && !p.runs.some((r) => r.kind === 'br');
  const frozen = p.frozen || tightInRound ? frozenLine(p) : null;
  return new Paragraph({
    // Propriedade "quebra de página antes" (não um caractere de quebra): se a
    // página anterior já encheu, não sobra uma página em branco.
    children: body,
    pageBreakBefore: p.pageBreakBefore || undefined,
    tabStops: p.tabs?.map((x) => ({ type: TabStopType.LEFT, position: tw(x) })),
    alignment:
      p.align === 'center' ? AlignmentType.CENTER : p.align === 'right' ? AlignmentType.RIGHT : p.align === 'both' ? AlignmentType.JUSTIFIED : AlignmentType.LEFT,
    indent:
      p.indentLeft || p.indentRight || p.hanging !== undefined
        ? { left: Math.round((p.indentLeft ?? 0) * 15), right: Math.round((p.indentRight ?? 0) * 15), ...(p.hanging !== undefined ? { hanging: tw(p.hanging) } : {}) }
        : undefined,
    spacing: {
      before: tw(p.spaceBefore ?? 0),
      after: tw(p.spaceAfter ?? 0),
      // Automática (Simples/Múltiplos) — nunca fixa nem "pelo menos" — fora da capa.
      ...(frozen !== null
        ? { line: Math.max(MIN_LINE, tw(frozen)), lineRule: LineRuleType.EXACT }
        : { line: p.line?.rule === 'auto' ? p.line.value : 240, lineRule: LineRuleType.AUTO }),
    },
    numbering: p.numbering ? { reference: p.numbering.ref, level: p.numbering.level, ...(p.numbering.instance ? { instance: p.numbering.instance } : {}) } : undefined,
    border: p.box
      ? Object.fromEntries(
          (['top', 'right', 'bottom', 'left'] as const).map((side, i) => [
            side,
            { style: strokeStyle(p.box!.line), size: Math.max(2, Math.round(p.box!.line.w * 6)), color: p.box!.line.color, space: Math.min(31, Math.round(p.box!.pad[i] * 0.75)) },
          ]),
        )
      : p.borderBottom || p.borderTop || p.borderLeft
        ? {
            // Vão até o texto em pontos (o Word vai até 31pt).
            ...(p.borderLeft ? { left: { style: strokeStyle(p.borderLeft), size: Math.max(2, Math.round(p.borderLeft.w * 6)), color: p.borderLeft.color, space: Math.min(31, Math.round(p.borderLeft.space * 0.75)) } } : {}),
            ...(p.borderBottom ? { bottom: { style: strokeStyle(p.borderBottom), size: Math.max(2, Math.round(p.borderBottom.w * 6)), color: p.borderBottom.color, space: Math.min(31, Math.round((p.borderBottom.space ?? 0) * 0.75)) } } : {}),
            ...(p.borderTop ? { top: { style: strokeStyle(p.borderTop), size: Math.max(2, Math.round(p.borderTop.w * 6)), color: p.borderTop.color, space: 0 } } : {}),
          }
        : undefined,
    // Espaçador herda a fonte do corpo (Normal) — com a altura exata, não
    // aparece fonte 1 no meio do texto; só o parágrafo de imagem é mínimo.
    // Parágrafo sem texto (espaço, âncora de imagem) em Simples: a altura vem
    // do tamanho da fonte da marca — do tamanho do espaço do Studio.
    run: p.mark ? runProps(p.mark.run, p.mark.face) : structural(p) !== undefined ? { size: structural(p) } : undefined,
    heading: p.heading ? [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3][p.heading - 1] : undefined,
    style: p.marker,
    shading: p.shade ? { fill: p.shade, color: 'auto', type: 'clear' as never } : undefined,
  });
};

/** Parágrafo mínimo no topo da célula segurando a arte de fundo (atrás do texto, dentro da célula). */
/**
 * `centered`: a célula é centralizada na vertical e a âncora é o único
 * parágrafo dela — fica no meio da célula, e a arte (metade pra cima, metade
 * pra baixo) acompanha quando a linha cresce (a bola com a seta entre dois
 * cards continua no meio deles, como no Studio).
 */
const backdropParagraph = (b: NonNullable<CellIR['backdrop']>, centered = false): Paragraph =>
  new Paragraph({
    spacing: { before: 0, after: 0, line: 240, lineRule: LineRuleType.AUTO },
    run: { size: 2 },
    children: [
      new ImageRun({
        ...(b.image.svg ? { type: 'svg', data: b.image.svg, fallback: { type: b.image.type, data: b.image.data } } : { type: b.image.type, data: b.image.data }),
        transformation: { width: Math.round(b.w), height: Math.round(b.h) },
        floating: {
          horizontalPosition: { relative: HorizontalPositionRelativeFrom.COLUMN, offset: emu(b.x ?? 0) },
          verticalPosition: { relative: VerticalPositionRelativeFrom.PARAGRAPH, offset: emu(centered ? -b.h / 2 + 1 : b.y ?? 0) },
          // Sem texto por cima (a bola entre dois cards): na frente — atrás, o
          // sombreamento das células vizinhas cobria.
          behindDocument: !b.front,
          allowOverlap: true,
          layoutInCell: true,
          lockAnchor: true,
        },
      } as never),
    ],
  });

/** Traço do Studio → do Word (tracejado e pontilhado também). */
const strokeStyle = (b: Stroke) => (b.style === 'dashed' ? BorderStyle.DASHED : b.style === 'dotted' ? BorderStyle.DOTTED : BorderStyle.SINGLE);
const border = (b?: Stroke): IBorderOptions =>
  b ? { style: strokeStyle(b), size: Math.max(2, Math.round(b.w * 6)), color: b.color } : { style: BorderStyle.NONE, size: 0, color: 'auto' };

const cellBorder = (b?: Stroke): IBorderOptions =>
  b ? border(b) : { style: BorderStyle.NIL, size: 0, color: 'auto' };

const toBlocks = (items: OutIR[], body = false): (Paragraph | Table)[] => {
  const out: (Paragraph | Table)[] = [];
  items.forEach((item, i) => {
    if (item.kind === 'p') {
      out.push(toParagraph(item));
      return;
    }
    // Duas tabelas coladas o Word funde numa só: separa com parágrafo mínimo.
    const prev = items[i - 1];
    if (prev?.kind === 't') {
      const sep: PIR = body ? { kind: 'p', runs: [], blank: true } : spacer(0.5);
      if (frozenTable(prev) && frozenTable(item)) Object.assign(sep, { blank: undefined, frozen: true });
      out.push(toParagraph(sep));
    }
    out.push(toTable(item));
  });
  return out;
};

/**
 * Montando o cabeçalho: a pílula do menu vira forma com o texto dentro (o
 * plano B não serve lá — no Word do Mac a imagem de fundo do cabeçalho
 * cobre a forma atrás do texto, seja qual for a ordem). O cabeçalho não
 * cresce nem quebra página, então peça pequena também pode.
 */
let inHeader = false;

/** Profundidade de formas arredondadas: o Word não aceita caixa de texto dentro de caixa de texto. */
let roundDepth = 0;
let roundShapes: RoundShape[] = [];
/** Altura útil da página: card mais alto que ela o Word quebra — a forma não continua na folha seguinte. */
let pageRoom = Infinity;
/** Células com fundo em volta: o sombreamento delas cobre o que vai atrás do texto. */
let shaded = 0;

/**
 * Card arredondado (técnica da Lex Design): a célula fica sem pintura e
 * guarda uma forma arredondada inline; dentro da caixa de texto dela, uma
 * tabela de uma célula com o conteúdo, de altura mínima a do Studio — cresce
 * quando alguém digita e acompanha o texto. Marcadores trocados no index.ts.
 */
/**
 * Só card simples vira forma: a forma não quebra de página e a caixa de
 * texto não aceita arte flutuante nem outra forma dentro — a moldura
 * arredondada de uma seção inteira (vários cards, fotos) fica tabela.
 */
const keepsRound = (c: CellIR) => Boolean(c.round) && roundable(c);
/** Parágrafo de 1pt que fecha a caixa de texto (round.ts), em px. */
const TAIL = 4 / 3;
const roundable = (cell: CellIR): boolean => {
  // Numeração automática dentro da caixa de texto o Word conta à parte: o
  // "1.3" do card virava "1.1" e a lista do documento se perdia depois dele.
  const plain = (items: OutIR[]): boolean =>
    items.every((k) => (k.kind === 'p' ? !k.numbering : k.rows.every((r) => r.cells.every((c) => !c.backdrop && !c.round && plain(c.children)))));
  // Contorno da forma é um só: lados diferentes (a linha do tempo virou a
  // borda de baixo do ícone) ficam na tabela.
  const b = cell.borders;
  const sides = b ? [b.top, b.right, b.bottom, b.left] : [];
  const even = !b || sides.every((x) => !x) || sameStroke(sides);
  return !cell.backdrop && even && plain(cell.children);
};
const sameStroke = (sides: (Stroke | undefined)[]) =>
  sides.length === 4 && sides.every((x) => x && x.color === sides[0]!.color && Math.abs(x.w - sides[0]!.w) < 0.5 && x.style === sides[0]!.style);
const adjOf = (radius: number, w: number, h: number) => Math.round(Math.min(50000, (radius / Math.max(1, Math.min(w, h))) * 100000));

/**
 * Plano B (round.ts): a célula fica na tabela, sem pintura, e a forma vai
 * atrás dela. Contorno da forma = o traço da maioria dos lados; o lado
 * diferente (a linha do tempo encostada no ícone) segue borda da célula.
 */
const sameLine = (x?: Stroke, y?: Stroke) => (!x && !y) || Boolean(x && y && x.color === y.color && Math.abs(x.w - y.w) < 0.5 && x.style === y.style);
/** Bordas da célula que o contorno da forma não desenha. */
const besides = (borders: CellIR['borders'], line?: Stroke): CellIR['borders'] => {
  const rest = Object.fromEntries(Object.entries(borders ?? {}).filter(([, x]) => x && !sameLine(x, line)));
  return Object.keys(rest).length ? rest : undefined;
};
const backCell = (cell: CellIR, height: number): { cell: CellIR; id: number; line?: Stroke } => {
  const b = cell.borders ?? {};
  const sides = (['top', 'right', 'bottom', 'left'] as const).map((k) => b[k]);
  const votes = sides.map((x) => sides.filter((y) => sameLine(x, y)).length);
  const best = Math.max(...votes);
  // Empate: fica sem contorno (os lados seguem bordas retas da célula).
  const line = sides.find((x, i) => votes[i] === best && (best > 2 || !x));
  const id = roundShapes.length;
  roundShapes.push({
    w: cell.width, h: height, radius: cell.round!.radius, adj: adjOf(cell.round!.radius, cell.width, height),
    fill: cell.fill, line, shadow: cell.round!.shadow, back: true, x: -(cell.margins?.[3] ?? 0), y: 0,
  });
  return { cell: { ...cell, round: undefined, fill: undefined, borders: besides(cell.borders, line) }, id, line };
};

const roundCell = (cell: CellIR, height: number, span: number): TableCell => {
  const id = roundShapes.length;
  const b = cell.borders;
  const line = b?.top && sameStroke([b.top, b.right, b.bottom, b.left]) ? b.top : undefined;
  const [mt, mr, mb, ml] = cell.margins ?? [0, 0, 0, 0];
  // O roundRect recua a área de texto 0,29 × o raio em cada lado (a parte
  // reta do canto). Dos lados e em cima a margem interna da forma desconta
  // (negativa se preciso) e leva o espaço do card — exata: como parágrafo
  // vazio o Word rendia mais alto, e tabela aninhada ignorava a margem da
  // célula. Embaixo o Word ignora margem negativa: o recuo sai do espaço do
  // último parágrafo, junto com o parágrafo de 1pt que fecha a caixa.
  const adj = adjOf(cell.round!.radius, cell.width, height);
  const back = Math.min(cell.width, height) * (adj / 100000) * 0.29289;
  const low = Math.min(mb, back + TAIL);
  const width = Math.max(1, cell.width - ml - mr);
  // Altura da forma = margem de cima + linhas + recuo de baixo + 1pt.
  const box = (top: number, centered = false): TIR => ({
    kind: 't',
    width,
    indent: 0,
    rows: [{ height: Math.max(0, height - top - back - TAIL), cells: [{ ...cell, width, margins: [0, 0, centered ? 0 : mb - low, 0], round: undefined, fill: undefined, notch: undefined, borders: undefined }] }],
  });
  // Conteúdo que já é uma tabela (ícone | texto) sobe pro lugar da de fora:
  // tabela dentro de célula obriga um parágrafo depois, e o card crescia.
  let top = mt;
  let inner = unwrap(box(mt));
  // Conteúdo centralizado direto na célula: o Word centraliza na linha de
  // dentro, então ela fica simétrica na forma (o que sobra embaixo — recuo +
  // 1pt — também em cima). Tabela desembrulhada já vem com as posições do
  // Studio (a célula centralizada some): fica pelo padding.
  if (cell.vAlign === 'center' && inner.rows[0]?.cells[0]?.children === cell.children) {
    top = back + TAIL;
    inner = box(top, true);
  }
  roundShapes.push({ w: cell.width, h: height, radius: cell.round!.radius, adj, fill: cell.fill, line, shadow: cell.round!.shadow, inset: [ml - back, mr - back, top - back, 0], flush: inHeader || undefined });
  roundDepth++;
  const table = toTable(inner);
  roundDepth--;
  return new TableCell({
    width: { size: tw(cell.width), type: WidthType.DXA },
    ...(span > 1 ? { columnSpan: span } : {}),
    margins: { top: 0, right: 0, bottom: 0, left: 0, marginUnitType: WidthType.DXA },
    verticalAlign: VerticalAlign.TOP,
    borders: { top: cellBorder(), bottom: cellBorder(), left: cellBorder(), right: cellBorder() },
    children: [toParagraph({ kind: 'p', runs: [], marker: `LexRoundOpen-${id}` }), table, toParagraph({ kind: 'p', runs: [], marker: `LexRoundClose-${id}` })],
  });
};

/** Altura de uma célula mesclada: a linha dela e as de baixo que continuam a mescla. */
const mergedHeight = (t: TIR, ri: number, from: number): number => {
  let h = t.rows[ri].height ?? 0;
  for (const row of t.rows.slice(ri + 1)) {
    let x = 0;
    const below = row.cells.find((c) => (x += tw(c.width)) - tw(c.width) === from);
    if (below?.vmerge !== 'continue') break;
    h += row.height ?? 0;
  }
  return h;
};

const toTable = (t: TIR): Table => {
  // Grade comum a todas as linhas: linhas com células diferentes (título do
  // card + corpo com ícone) na mesma tabela, cada célula ocupando as colunas
  // da grade que cobre.
  const edges = new Set<number>([0]);
  for (const row of t.rows) {
    let x = 0;
    for (const c of row.cells) edges.add((x += tw(c.width)));
  }
  const grid = [...edges].sort((a, b) => a - b);
  const widths = grid.slice(1).map((e, i) => e - grid[i]);
  const spanOf = (from: number, to: number) => grid.filter((e) => e > from && e <= to).length;
  // Mescla vertical cujo card foi pro plano B: as linhas de baixo também
  // ficam sem pintura (o sombreamento delas cobriria os cantos de baixo).
  const backedMerge = new Map<number, Stroke | undefined>();
  return new Table({
    layout: TableLayoutType.FIXED,
    width: { size: widths.reduce((a, b) => a + b, 0), type: WidthType.DXA },
    columnWidths: widths,
    indent: t.indent ? { size: Math.round(t.indent * 15), type: WidthType.DXA } : undefined,
    borders: {
      top: border(), bottom: border(), left: border(), right: border(), insideHorizontal: border(), insideVertical: border(),
    },
    margins: { top: 0, bottom: 0, left: 0, right: 0 },
    rows: t.rows.map((row, ri) => {
      // Linha de texto que no Studio termina no próprio conteúdo: sem altura
      // definida, cresce e encolhe com a edição (pedido da equipe). Card
      // arredondado (a forma tem altura própria), arte de fundo e mesclas
      // continuam com a altura do Studio.
      const free =
        row.fit && !row.exact && !inHeader && row.cells.every((c) => !c.round && !c.backdrop && !c.vmerge && !allParagraphs(c.children).some((p) => p.frozen)) &&
        row.cells.some((c) => allParagraphs(c.children).some((p) => p.runs.some((x) => x.kind === 'text' && x.text.trim())));
      // A altura do Studio já inclui a borda de cima/baixo (border-box); o Word
      // soma a borda por fora — sem descontar, cada linha com fio crescia
      // ~0,5pt e o Sumário de 40 linhas transbordava (AKAD 2306e183).
      const edge = Math.max(0, ...row.cells.map((c) => Math.max(c.borders?.top?.w ?? 0, c.borders?.bottom?.w ?? 0)));
      return new TableRow({
          cantSplit: true,
          height: row.height && !free ? { value: tw(Math.max(1, row.height - edge)), rule: row.exact ? HeightRule.EXACT : HeightRule.ATLEAST } : undefined,
          children: row.cells.map((card, ci) => {
            const from = row.cells.slice(0, ci).reduce((a, c) => a + tw(c.width), 0);
            const span = spanOf(from, from + tw(card.width));
            // Card arredondado: forma com o conteúdo dentro quando ela comporta.
            // Peça pequena (o "ou" redondo, etiqueta de uma linha) não: o
            // parágrafo da forma soma alguns px, e em página cheia empurrava a
            // última linha pra folha seguinte. O resto vai pelo plano B (forma
            // atrás da célula); dentro de caixa de texto, nem ele — fica reto.
            if (card.round && roundDepth === 0 && !card.vmerge && (row.height ?? 0) >= (inHeader ? 4 : 28) && row.height! <= pageRoom && roundable(card)) return roundCell(card, row.height!, span);
            const tall = card.vmerge === 'restart' ? mergedHeight(t, ri, from) : row.height ?? 0;
            const backed = card.round && roundDepth === 0 && !shaded && !card.backdrop && card.vmerge !== 'continue' && tall >= 4 && tall <= pageRoom ? backCell(card, tall) : undefined;
            if (card.vmerge === 'restart') backedMerge.delete(from);
            if (backed && card.vmerge === 'restart') backedMerge.set(from, backed.line);
            const cell =
              backed?.cell ??
              (card.vmerge === 'continue' && backedMerge.has(from)
                ? { ...card, round: undefined, fill: undefined, notch: undefined, borders: besides(card.borders, backedMerge.get(from)) }
                : card.round
                  ? { ...card, round: undefined, borders: card.round.square ?? card.borders }
                  : card);
            // Padding de cima/baixo vira espaçamento do parágrafo, não margem da
            // célula: o Word aplica a MAIOR margem vertical da linha a todas as
            // células (medido: ícone ao lado de card com 20px de padding ganhava
            // 40px) — com espaçamento, cada célula tem o seu, e a grade da
            // tabela pode ser uma só.
            // Célula centralizada: o Word já centraliza — o espaço de cima que
            // posicionava o conteúdo no Studio deslocava de novo (logo baixo).
            // Com arte de fundo, não: a arte é ancorada no primeiro parágrafo e
            // a centralização a levaria junto — posições do Studio, pelo topo.
            const artCentered = Boolean(cell.backdrop?.center) && cell.vAlign === 'center';
            // Forma atrás (plano B) é ancorada no primeiro parágrafo: posições do
            // Studio, pelo topo, como a arte de fundo.
            const centered = cell.vAlign === 'center' && (!cell.backdrop || artCentered) && !backed;
            // Linha sem altura: o espaço interno é que dá o tamanho — fica mesmo centralizado.
            const [mt, , mb] = centered && !free ? [0, 0, 0] : cell.margins ?? [0, 0, 0, 0];
            let items = cell.children;
            // Linha apertada dentro de célula: aqui o Word não corta o aperto
            // em cima (no corpo corta) — a letra fica onde ficaria em Simples,
            // metade do aperto abaixo do Studio. Sai do espaço que vem antes
            // (o do parágrafo, depois o espaçador de cima).
            // Cópia: o mesmo IR pode ser montado duas vezes (menu do cabeçalho + transbordo).
            items = items.map((k) => (k.kind === 'p' ? { ...k } : k));
            items.forEach((k, i) => {
              if (k.kind !== 'p' || !k.tight) return;
              let excess = 3 * k.tight; // a compensação (1/4) + metade do aperto (2/4)
              const own = Math.min(excess, k.spaceBefore ?? 0);
              k.spaceBefore = (k.spaceBefore ?? 0) - own;
              excess -= own;
              const prev = items[i - 1];
              if (excess > 0.5 && prev?.kind === 'p' && prev.spacer !== undefined && !prev.runs.length) {
                const cut = Math.min(excess, Math.max(0, prev.spacer - 1));
                items[i - 1] = { ...prev, ...spacer(prev.spacer - cut) };
              }
              k.tight = undefined;
            });
            // Linha sem altura: o espaço das pontas é o tamanho da célula, não posição.
            if (centered && !free) {
              items = items.filter((k, i) => !(k.kind === 'p' && k.spacer !== undefined && (i === 0 || i === items.length - 1) && !k.bookmark));
              // Só nas pontas da célula: o espaço entre uma tabela e o texto
              // de baixo (calendário → "Comunicação em até…") é conteúdo.
              // Parágrafo com barra: o espaço dele é padding dentro da barra, fica.
              const first = items[0];
              if (first?.kind === 'p') first.spaceBefore = first.borderLeft?.inner[0] ?? 0;
              const last = items[items.length - 1];
              if (last?.kind === 'p') last.spaceAfter = last.borderLeft?.inner[1] ?? 0;
            }
            // Célula de linha fixa (capa, texto sobre arte): os vãos daqui também.
            const frozen = items.some((k) => k.kind === 'p' && k.frozen);
            const gap = (px: number): PIR => ({ ...spacer(px), frozen: frozen || undefined });
            if (mt >= 0.5) items = [gap(mt), ...items];
            if (mb >= 0.5) {
              const last = items[items.length - 1];
              if (last?.kind === 'p' && !last.spacer && !last.blank) last.spaceAfter = (last.spaceAfter ?? 0) + mb;
              else items = [...items, gap(mb)];
            }
            // Espaçador vizinho de um parágrafo de texto vira espaço antes/depois
            // dele: mesma altura, sem o ¶ vazio que o time de projetos achava
            // no meio dos cards e do menu ("espaços de texto que dificultam a
            // edição"). Fica o espaçador colado em tabela (o Word precisa dele),
            // na capa de linha fixa e nas âncoras de arte.
            if (!frozen && !backed && !cell.backdrop) {
              const inner = cell.width - (cell.margins?.[1] ?? 0) - (cell.margins?.[3] ?? 0);
              items = foldSpacers(boxedText(ruledText(items, inner), inner, cell.fill));
            }
            // Dentro da caixa de texto do card arredondado o Word ignora a
            // margem da célula pra tabela aninhada: o recuo vai na tabela.
            const ml = cell.margins?.[3] ?? 0;
            if (roundDepth > 0 && ml) items = items.map((k) => (k.kind === 't' ? { ...k, indent: k.indent + ml } : k));
            if (backed) {
              const first = items[0];
              items =
                first?.kind === 'p' && !first.blank && !(first.spaceBefore ?? 0)
                  ? [{ ...first, back: backed.id }, ...items.slice(1)]
                  : [{ kind: 'p', runs: [], tiny: true, back: backed.id }, ...items];
            }
            const shade = cell.fill ?? cell.notch;
            if (shade) shaded++;
            const children = toBlocks(items);
            if (shade) shaded--;
            // Arte centralizada sem texto: a âncora é o único parágrafo (senão o
            // parágrafo vazio de baixo deslocaria o centro).
            if (artCentered && items.every((k) => k.kind === 'p' && !k.runs.length && !k.bookmark)) children.splice(0, children.length);
            if (cell.backdrop) children.unshift(backdropParagraph(cell.backdrop, artCentered));
            // Célula tem que terminar em parágrafo.
            if (!children.length || children[children.length - 1] instanceof Table) children.push(toParagraph(gap(0.5)));
            return new TableCell({
              width: { size: tw(cell.width), type: WidthType.DXA },
              ...(span > 1 ? { columnSpan: span } : {}),
              ...(cell.vmerge ? { verticalMerge: cell.vmerge === 'restart' ? VerticalMergeType.RESTART : VerticalMergeType.CONTINUE } : {}),
              shading: cell.fill ?? cell.notch ? { fill: (cell.fill ?? cell.notch)!, color: 'auto', type: 'clear' as never } : undefined,
              margins: cell.margins
                ? { top: 0, right: tw(cell.margins[1]), bottom: 0, left: tw(cell.margins[3]), marginUnitType: WidthType.DXA }
                : undefined,
              verticalAlign: backed ? VerticalAlign.TOP : cell.vAlign === 'center' && (!cell.backdrop || (cell.backdrop.center && cell.vAlign === 'center')) ? VerticalAlign.CENTER : cell.vAlign === 'bottom' ? VerticalAlign.BOTTOM : VerticalAlign.TOP,
              // Lado sem borda fica "não definido" (nil): "nenhuma" explícita na
              // célula vizinha apagava a borda do card ao lado no Word.
              borders: {
                top: cellBorder(cell.borders?.top), bottom: cellBorder(cell.borders?.bottom), left: cellBorder(cell.borders?.left), right: cellBorder(cell.borders?.right),
              },
              children,
            });
          }),
        });
    }),
  });
};

// ---------------------------------------------------------------------------
// Rodapé
// ---------------------------------------------------------------------------

/** Marcador trocado depois (index.ts) pelos campos PAGE/NUMPAGES do Word. */
export const PAGE_FIELD = '§LEXPAGE§';

/** Níveis da numeração automática do Studio e os estilos do marcador. */
const CLAUSE_LEVELS = 6;
const CLAUSE_FORMATS: Record<string, (typeof LevelFormat)[keyof typeof LevelFormat]> = {
  '': LevelFormat.DECIMAL, '1': LevelFormat.DECIMAL,
  a: LevelFormat.LOWER_LETTER, A: LevelFormat.UPPER_LETTER,
  i: LevelFormat.LOWER_ROMAN, I: LevelFormat.UPPER_ROMAN,
};

/**
 * Rodapé do Studio (texto + "02/28") → rodapé do Word: tabela sem borda com
 * o texto e a numeração como campo (atualiza sozinha quando o conteúdo cresce).
 */
type BuiltFooter = {
  footer: Footer;
  distance: number;
  offsets: PageOffsets | null;
  atTop?: { blocks: () => (Paragraph | Table)[]; top: number };
};

const buildFooter = (layout: DocumentLayout, pageIndex: number, pad: { left: number; right: number }, ctx: Ctx): BuiltFooter => {
  const page = layout.pages[pageIndex];
  const footer = page?.footer;
  // Sem rodapé: parágrafo mínimo — um vazio no estilo Normal ocupava uma linha no pé da capa.
  if (!footer?.number) return { footer: new Footer({ children: [new Paragraph({ spacing: { before: 0, after: 0, line: 240, lineRule: LineRuleType.AUTO }, run: { size: 2 }, children: [] })] }), distance: 0, offsets: null };
  const num = footer.number;
  const offsets = pageNumbering(layout, pageIndex);
  const numFace = ctx.fonts.resolve(num.style.font, num.style.weight, num.style.italic);
  if (numFace) ctx.used.add(numFace);
  // Número com folga (o Word desenha "06/09" um pouco mais largo e quebrava).
  const numW = num.box.w + 12;
  const textW = Math.max(1, num.box.x - 12 - pad.left);
  const region = { x: pad.left, y: 0, w: textW, h: 0 };
  const text = footer.text ? textToParagraphs({ ...footer.text, box: { ...footer.text.box, x: pad.left } }, region, ctx) : [];
  const numberParagraph: PIR = {
    kind: 'p',
    align: num.align === 'right' ? 'right' : num.align === 'center' ? 'center' : 'left',
    runs: [{ kind: 'text', text: PAGE_FIELD, run: { ...num.style, t: PAGE_FIELD, link: null }, face: numFace }],
  };
  const table: TIR = {
    kind: 't',
    width: textW + numW,
    indent: 0,
    rows: [{ cells: [
      { width: textW, vAlign: 'bottom', children: text.length ? text : [{ kind: 'p', runs: [] }] },
      { width: numW, vAlign: 'bottom', children: [numberParagraph] },
    ] }],
  };
  const lowest = Math.max(bottom(num.box), footer.text ? bottom(footer.text.box) : 0);
  // "Rodapé" no alto da página (faixa com título e "02/12" em cima): vai pro
  // cabeçalho do Word. No rodapé, a distância da borda de baixo comia a
  // página inteira e sobrava uma linha de corpo por folha.
  if (lowest < page.box.y + page.box.h / 2) {
    const top = Math.min(num.box.y, footer.text ? footer.text.box.y : num.box.y) - page.box.y;
    return { ...buildFooter(layout, -1, pad, ctx), offsets, atTop: { blocks: () => [...toBlocks([table]), toParagraph(spacer(0.5))], top } };
  }
  return {
    footer: new Footer({ children: [...toBlocks([table]), toParagraph(spacer(0.5))] }),
    distance: Math.max(0, page.box.y + page.box.h - lowest),
    offsets,
  };
};

// ---------------------------------------------------------------------------
// Documento
// ---------------------------------------------------------------------------

export type BuildInput = {
  layout: DocumentLayout;
  fonts: FontResolver;
  assets: Assets;
  /** Imagem de cada página inteira que vira fundo no cabeçalho (capa inclusive). */
  background: (pageIndex: number) => Promise<ImageData | null>;
  /** Páginas cujo conteúdo inteiro vai no cabeçalho (capa: não editável). */
  coverPages: Set<number>;
};

export const buildDocument = async ({ layout, fonts, assets, background, coverPages }: BuildInput) => {
  const ctx: Ctx = { fonts, assets, used: new Set(), pending: [], usage: new Map(), lists: new Map(), seq: null, instances: 0, figmaLists: new Map(), clauses: [], clauseFormats: [] };
  const { meta } = layout;
  const pageW = meta.pageWidthPx;
  const pageH = meta.pageHeightPx;
  const pad = {
    top: meta.paddingTopPx ?? 0,
    right: meta.paddingRightPx ?? 0,
    bottom: meta.paddingBottomPx ?? 0,
    left: meta.paddingLeftPx ?? 0,
  };

  // Seção nova quando o cabeçalho muda: fundo (capa, sumário, abertura de
  // capítulo — com quebra de página) ou aba ativa do menu (guia da Lex: uma
  // seção por tópico do menu, contínua).
  /**
   * Abertura de capítulo (AKAD 2306e183): moldura do tamanho da folha com
   * degradê e círculos translúcidos atrás da lista. A tabela não tem círculo
   * nem degradê — cada círculo virava um retângulo de cor nas células, e a
   * ilustração se perdia entre eles. Essa arte vai como imagem no cabeçalho
   * (como a capa); textos, lista e ilustrações seguem editáveis por cima.
   */
  const decorOf = (i: number): { frames: LayoutNode[]; decor: LayoutNode[] } | null => {
    if (coverPages.has(i)) return null;
    const own = layout.blocks.filter((b) => b.page === i && b.tree);
    if (own.length !== 1) return null;
    const frames: LayoutNode[] = [];
    let n = own[0].tree!;
    while (n.k === 'box' && n.box.h >= pageH * 0.85) {
      frames.push(n);
      if (n.kids.length !== 1 || n.kids[0].k !== 'box') break;
      n = n.kids[0];
    }
    const frame = frames[frames.length - 1];
    if (!frame || frame.k !== 'box') return null;
    const decor = frame.kids.filter((k) => roundish(k) && !hasText(k) && !everyNode(k).some((x) => x.k === 'img' || x.k === 'raster') && Math.min(k.box.w, k.box.h) >= 40);
    if (decor.length < 3) return null;
    // Ilustração misturada com o degradê (mix-blend-mode): no Word ela vinha
    // com o fundo branco do arquivo — vai junto na arte.
    const blended = frame.kids.filter((k) => !hasText(k) && everyNode(k).some((x) => x.k === 'img' && x.blend));
    return { frames, decor: [...decor, ...blended] };
  };
  const decorPages = new Map(layout.pages.map((p) => [p.index, decorOf(p.index)] as const).filter(([, d]) => d));
  const bgKey = (i: number) => {
    const p = layout.pages[i];
    if (coverPages.has(i)) return `cover:${i}`;
    if (decorPages.has(i)) return `decor:${i}`;
    return p?.bgImage ?? (p?.bgColor && p.bgColor !== 'ffffff' ? `color:${p.bgColor}` : 'none');
  };
  /** O número do rodapé como texto da página, no lugar dele (o campo PAGE entra no index.ts). */
  // Número no corpo ocupa só onde o texto dele está (com folga pra um dígito
  // a mais): a caixa do Studio, larga, passava por cima do "Sumário" ao lado
  // e os dois saíam um embaixo do outro.
  const numberNode = (num: NonNullable<NonNullable<DocumentLayout['pages'][number]['footer']>['number']>): LayoutNode => {
    const ink = num.ink && num.ink.w > 0 ? num.ink : null;
    const box = ink ? { x: ink.x, y: num.box.y, w: Math.min(ink.w + num.style.size * 0.7, pageW - (ink.x - layout.pages[0].box.x)), h: num.box.h } : num.box;
    return {
      k: 'text',
      id: -1,
      box,
      paras: [{ align: ink ? 'left' : num.align, lineHeight: num.box.h, fontSize: num.style.size, runs: [{ ...num.style, t: PAGE_FIELD, link: null, width: box.w, lines: 1 }], list: null, first: num.box.y, last: num.box.y }],
      abs: false,
    } as unknown as LayoutNode;
  };
  /** Página de um bloco só, do tamanho da folha, com texto descendo até a linha do número. */
  const textOnNumberLine = (i: number): boolean => {
    const num = layout.pages[i]?.footer?.number;
    const own = layout.blocks.filter((b) => b.page === i && b.tree);
    if (!num || own.length !== 1 || own[0].tree!.k !== 'box' || own[0].box.h < pageH * 0.85) return false;
    const texts = everyNode(own[0].tree!).filter((n) => n.k === 'text');
    return texts.some((n) => bottom(n.box) > num.box.y && n.box.y < bottom(num.box));
  };
  const groups: { pages: number[]; key: string; bg: string; alone?: boolean }[] = [];
  for (const p of layout.pages) {
    const bg = bgKey(p.index);
    const key = `${bg}#${coverPages.has(p.index) ? '' : p.nav?.sig ?? ''}`;
    // Página com a faixa na linha do número: seção própria (sem rodapé, ver abaixo).
    const alone = coverPages.has(p.index) || textOnNumberLine(p.index);
    if (groups.length && groups[groups.length - 1].key === key && !alone && !groups[groups.length - 1].alone) groups[groups.length - 1].pages.push(p.index);
    else groups.push({ key, bg, pages: [p.index], alone });
  }

  // Área que o bloco ocupa de verdade — inclusive o que transborda a caixa
  // dele (o número grande do Sumário sobe 9px além do bloco).
  const extent = (tree: LayoutNode): Box => union(leaves([tree]).length ? leaves([tree]) : [tree]);
  const firstParagraph = (items: OutIR[]): PIR | null => {
    for (const item of items) {
      if (item.kind === 'p') return item;
      for (const cell of item.rows[0]?.cells ?? []) {
        const found = firstParagraph(cell.children);
        if (found) return found;
      }
    }
    return null;
  };

  /**
   * Bloco de título (h1–h3 do Studio, ou selo de capítulo com número de
   * nível 1): o texto vira Título 1/2/3 do Word — navegação e sumário
   * funcionam.
   */
  const markHeadings = (block: (typeof layout.blocks)[number], placed: OutIR[]) => {
    const paragraphs = allParagraphs(placed);
    const chapter = paragraphs.some((p) => p.numbering?.ref === 'clauses' && p.numbering.level === 0);
    const native = { h1: 1, h2: 2, h3: 3 }[block.type] as 1 | 2 | 3 | undefined;
    if (!chapter && !native) return;
    const title = paragraphs.find((p) => !p.numbering && p.runs.some((r) => r.kind === 'text' && r.text.trim()));
    if (title) title.heading = native ?? 1;
  };


  // Corpo de texto = fonte/tamanho/entrelinha mais usados no documento: é o
  // estilo Normal e a linha em branco entre tópicos.
  const tally = new Map<string, number>();
  const scan = (n: LayoutNode | null): void => {
    if (!n) return;
    if (n.k === 'box') return n.kids.forEach(scan);
    if (n.k !== 'text') return;
    for (const para of n.paras) {
      for (const r of para.runs) {
        if (!r.t) continue;
        const face = fonts.resolve(r.font, r.weight, r.italic);
        const key = `${face?.family ?? r.font}|${halfPt(r.size)}|${para.lineHeight ?? r.size * 1.2}|${face ? '1' : ''}`;
        tally.set(key, (tally.get(key) ?? 0) + r.t.length);
      }
    }
  };
  layout.blocks.forEach((b) => scan(b.tree));
  const [bodyFamily, bodySizeHalf, bodyLinePx] = ([...tally.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 'Arial|20|18').split('|');
  const bodyLine = Number(bodyLinePx) || 18;
  // Medidas do corpo deste documento. As variáveis do módulo são de todos:
  // com dois downloads ao mesmo tempo, o outro trocava os valores no meio da
  // montagem e o espaçamento saía com a fonte dele. Reposto antes de cada
  // trecho síncrono que as lê (rodapé, conversão final).
  const docSimpleRatio = fonts.resolve(bodyFamily, 400, false)?.lineHeight ?? 1.2;
  const docBodyHalf = Number(bodySizeHalf) || 20;
  const useBodyMetrics = () => {
    simpleRatio = docSimpleRatio;
    bodyHalf = docBodyHalf;
  };
  useBodyMetrics();

  type SectionIR = {
    gi: number;
    body: OutIR[];
    nav: OutIR[];
    headerBg: Paragraph;
    /** Fundo das páginas de transbordo (a primeira fica com headerBg). */
    overflowBg: Paragraph | null;
    headerLogos: Paragraph[];
    foot: ReturnType<typeof buildFooter>;
    marginTop: number;
    headerDistance: number;
  };
  const sectionsIR: SectionIR[] = [];
  /** Logos tirados do corpo por seção: vão pro cabeçalho, na mesma posição da página. */
  let headerImages: { image: ImageData; box: Box }[] = [];
  /** Capa: margem de baixo até o último texto (senão o "São Paulo/SP" do pé pula de página). */
  const coverBottom = new Map<number, number>();
  // Seções cujo número de página vai no corpo (sem rodapé).
  const numberInBody = new Set<number>();
  /** Bloco → onde vai o indicador dele se for destino de link (o título, senão o primeiro parágrafo). */
  const targets = new Map<string, PIR>();
  let pageOffsets: PageOffsets | null = null;
  // Onde o conteúdo anterior terminou. Atravessa a troca de seção contínua (só
  // a aba do menu mudou): o vão é o do Studio, não a distância do topo da página.
  let cursor: { page: number; y: number; slide: boolean } | null = null;
  // Espaço entre tópicos em linhas em branco do corpo de texto (guia da Lex:
  // "manter o espaçamento definido no corpo"), não em px quebrados do Figma.
  // Arredonda pra baixo (só sobe com folga): arredondar 1,6 linha pra 2 em
  // cada vão somava ~10px por bloco e a página do Studio transbordava no Word.
  // Vão menor que uma linha do corpo fica exato (espaço antes do parágrafo,
  // ou parágrafo-vão que cresce entre tabelas): arredondar pra uma linha
  // inteira somava pontos em cada bloco e a página cheia do Studio transbordava.
  // Blocos para onde algum link do documento aponta (os tópicos do menu).
  const linked = new Set<string>();
  const scanLinks = (n: LayoutNode | null): void => {
    if (n?.k === 'text') for (const p of n.paras) for (const r of p.runs) if (r.link && !/^https?:|^mailto:/.test(r.link)) linked.add(r.link);
    if (n?.k === 'box') n.kids.forEach(scanLinks);
  };
  layout.blocks.forEach((b) => scanLinks(b.tree));
  layout.pages.forEach((pg) => scanLinks(pg.nav?.tree ?? null));
  // Cabeçalho feito de conteúdo: o mesmo bloco no alto de 3+ páginas ("Voltar
  // ao menu · VOCÊ ESTÁ EM …" do AKAD 904f). Correndo, caía no meio da folha.
  const textOf = (n: LayoutNode | null): string =>
    !n ? '' : n.k === 'text' ? n.paras.map((p) => p.runs.map((r) => r.t ?? '').join('')).join(' ') : n.k === 'box' ? n.kids.map(textOf).join(' ') : '';
  const headKey = (b: DocumentLayout['blocks'][number]) => textOf(b.tree).trim().split(/\s+/).slice(0, 3).join(' ');
  const pageHeads = layout.pages.map((pg) => layout.blocks.find((b) => b.page === pg.index && b.tree)).filter((b): b is DocumentLayout['blocks'][number] => Boolean(b && b.tree && b.tree.box.y - layout.pages[b.page].box.y <= 12 && headKey(b)));
  const headCount = new Map<string, number>();
  for (const b of pageHeads) headCount.set(headKey(b), (headCount.get(headKey(b)) ?? 0) + 1);
  const runningHeads = new Set(pageHeads.filter((b) => (headCount.get(headKey(b)) ?? 0) >= 3).map((b) => b.blockId));
  /** Bloco que abre um tópico: alvo do menu, ou só um título curto (com subtítulo) em letra maior que o corpo. */
  const opensTopic = (block: DocumentLayout['blocks'][number]) => {
    if (linked.has(block.blockId)) return true;
    const texts: Extract<LayoutNode, { k: 'text' }>[] = [];
    const collect = (n: LayoutNode | null): void => {
      if (n?.k === 'text') texts.push(n);
      else if (n?.k === 'box') n.kids.forEach(collect);
    };
    collect(block.tree);
    const chars = texts.reduce((a, t) => a + t.paras.reduce((b, p) => b + p.runs.reduce((c, r) => c + (r.t?.length ?? 0), 0), 0), 0);
    const biggest = Math.max(0, ...texts.flatMap((t) => t.paras.map((p) => p.fontSize)));
    return chars > 0 && chars <= 160 && texts.length <= 3 && biggest >= 1.25 * (docBodyHalf / 1.5);
  };
  /** O bloco sai como uma linha de tabela só (ou só texto): o Word não a parte entre páginas. */
  const oneRow = (out: OutIR[]) => {
    const tables = out.filter((k): k is TIR => k.kind === 't');
    return tables.length === 0 || (tables.length === 1 && tables[0].rows.length === 1);
  };
  /**
   * O Studio pôs o bloco na página seguinte. A quebra fica:
   * - cabeçalho feito de conteúdo, repetido no alto das páginas;
   * - bloco de design que abre um tópico, depois de outro de design (o título
   *   não sobra sozinho no pé da folha);
   * - estrutura de várias linhas (design ou tabela) que cabe numa folha: o
   *   Studio a levou inteira, e correndo ela partia — cabeçalho da linha do
   *   tempo numa folha e os cards na outra (Aurora d0da), a tabela "Situação |
   *   Multa" entre as páginas 7 e 8 (cartilha IVECO 8b9b725e).
   * Linha única (item da lista, card, aviso) corre — a linha não parte, e o
   * time de projetos achava "uma quebra de página em toda nova página" (dez/2026).
   */
  const designedBreak = (prevPage: number, block: DocumentLayout['blocks'][number], out: OutIR[]) => {
    const last = layout.blocks.filter((b) => b.page === prevPage && b.tree).at(-1);
    if (runningHeads.has(block.blockId)) return true;
    if (block.type === 'design_block' && last?.type === 'design_block' && opensTopic(block)) return true;
    return (block.type === 'design_block' || block.type === 'table') && !oneRow(out) && extent(block.tree!).h <= pageH * 0.85;
  };
  const blanksFor = (gap: number) => (gap < bodyLine * 0.95 ? 0 : Math.max(1, Math.floor(gap / bodyLine + 0.2)));
  for (const [gi, group] of groups.entries()) {
    const pageTop = (i: number) => layout.pages[i].box.y;
    const blocks = layout.blocks.filter((b) => group.pages.includes(b.page) && b.tree);
    const body: OutIR[] = [];
    // Margem de cima da seção: onde o conteúdo começa na primeira página dela
    // (a página do Sumário encosta no topo; as de texto respeitam o padding).
    const firstTop = blocks.length ? extent(blocks[0].tree!).y - pageTop(blocks[0].page) : pad.top;
    // Menu no cabeçalho: o corpo começa abaixo dele (senão o Word empurra o
    // corpo pra baixo do cabeçalho E ainda soma o vão até o primeiro bloco).
    const nav = group.bg.startsWith('cover:') ? null : layout.pages[group.pages[0]]?.nav;
    const navBottom = nav ? bottom(nav.tree.box) - pageTop(group.pages[0]) : 0;
    // Faixa de título/número no alto (rodapé do Studio posto em cima): fica
    // no cabeçalho do Word, e o corpo começa abaixo dela — o que o bloco
    // tinha atrás da faixa sai do topo dele (trimTop).
    const band = group.bg.startsWith('cover:') ? null : layout.pages[group.pages[0]]?.footer;
    const bandBottom = band?.number && Math.max(bottom(band.number.box), band.text ? bottom(band.text.box) : 0) - pageTop(group.pages[0]);
    const topBand = bandBottom && bandBottom < pageH / 2 ? bandBottom + 8 : 0;
    const marginTop = Math.max(0, Math.min(pad.top, firstTop), Math.min(firstTop, navBottom), topBand);
    if (gi > 0 && groups[gi - 1].bg !== group.bg) {
      cursor = null;
    }
    if (group.bg.startsWith('cover:')) {
      // Capa: a arte está no cabeçalho; aqui só os textos, no lugar deles.
      const texts: LayoutNode[] = [];
      const collect = (n: LayoutNode | null): void => {
        if (!n) return;
        if (n.k === 'text') texts.push(n);
        else if (n.k === 'box') n.kids.forEach(collect);
      };
      blocks.forEach((b) => collect(b.tree));
      // Número da página da capa vai no corpo, no lugar dele, e a seção fica
      // sem rodapé: o Word não deixa o corpo entrar na área do rodapé, e o
      // texto que desce até a linha do número ("Apresentação · … | Sumário"
      // ao lado do "06/128", AKAD 2306e183) ia sozinho pra folha seguinte —
      // página fantasma com a arte do cabeçalho.
      const footer = layout.pages[group.pages[0]]?.footer;
      if (footer?.number && texts.length) {
        texts.push(numberNode(footer.number));
        if (footer.text) texts.push(footer.text);
        numberInBody.add(gi);
      }
      markStacks(texts);
      if (texts.length) {
        const top = pageTop(group.pages[0]);
        const cover = await renderRegion(texts, { x: pad.left, y: top + marginTop, w: pageW - pad.left - pad.right, h: pageH }, ctx);
        freezeLines(cover, false);
        body.push(...cover);
        // Margem de baixo mínima: na capa tudo vem posto a partir do topo, e a
        // margem só servia pra empurrar a última linha (o Word desenha cada
        // linha uns pontos mais baixo que o Studio) pra uma folha em branco.
        coverBottom.set(gi, Math.min(4, Math.max(0, top + pageH - bottom(union(texts)) - 8)));
      }
    } else {
      const newBackground = gi === 0 || groups[gi - 1].bg !== group.bg;
      // Faixa do bloco na linha do número ("Definições · … | Sumário" ao lado
      // do "13/128"): como na capa, o número entra no bloco, no lugar dele, e
      // a seção fica sem rodapé — senão a faixa não cabia acima do rodapé e ia
      // sozinha pra uma folha nova. Só se toda página da seção for assim.
      const inlineNumber = group.pages.every(textOnNumberLine);
      if (inlineNumber) {
        numberInBody.add(gi);
        // Sem rodapé, a faixa vai até o pé: margem de baixo mínima (como a capa).
        coverBottom.set(gi, 4);
      }
      for (let bi = 0; bi < blocks.length; bi++) {
        const block = blocks[bi];
        const page = layout.pages[block.page];
        // Fundo branco sobre página branca não é fundo (vira texto solto, não
        // tabela). Página com imagem de fundo: vale a cor da imagem ali embaixo.
        // Só página de cor lisa: fundo em imagem vai como foi salvo, sem adivinhar cor.
        const pageColor = page?.bgImage ? null : page?.bgColor ?? 'ffffff';
        const num = inlineNumber ? page?.footer?.number : undefined;
        // Página com a arte no cabeçalho (decorOf): a moldura fica sem pintura e sem os círculos.
        const art = decorPages.get(block.page);
        const bare = (n: LayoutNode): LayoutNode =>
          art?.frames.includes(n) && n.k === 'box' ? ({ ...n, fill: undefined, shadow: undefined, kids: n.kids.filter((k) => !art.decor.includes(k)).map(bare) } as LayoutNode) : n;
        const plain = bare(block.tree!);
        const source = num && plain.k === 'box' ? ({ ...plain, kids: [...plain.kids, numberNode(num)] } as LayoutNode) : plain;
        let tree = nestShapes(await solidify(pageColor ? stripSame(source, pageColor) : source, ctx));
        // Logo solto no topo da primeira página da seção (Sumário, Quadro
        // resumo): vai pro cabeçalho; o título fica como texto na página.
        if (bi === 0 && newBackground) {
          const top = pageTop(block.page);
          const logos = looseImages(tree).filter((l) => l.box.y - top < pageH * 0.2 && l.box.w <= pageW * 0.35 && l.box.h <= pageH * 0.15);
          for (const logo of logos) {
            const image = logo.k === 'img' ? await ctx.assets.image(logo.src, logo.box.w, logo.box.h) : await ctx.assets.raster(logo.id, logo.box);
            if (image) headerImages.push({ image, box: { ...logo.box, x: logo.box.x - page.box.x, y: logo.box.y - top } });
          }
          if (logos.length) tree = without(tree, new Set(logos));
        }
        // Ícone do título que desce ao lado do texto seguinte (o globo da
        // "Transferência internacional"): título + texto seguinte numa coluna,
        // o ícone na outra — a imagem fica numa célula e acompanha o texto.
        const next = blocks[bi + 1];
        const hanging = next?.tree && next.page === block.page ? looseImages(tree)[0] : undefined;
        let joined: typeof next | undefined;
        if (hanging) {
          const rest = without(tree, new Set([hanging]));
          const own = extent(rest);
          const nextArea = extent(next!.tree!);
          // Direita do conteúdo de verdade (textos, imagens) — a caixa pode ter a largura toda (linha embaixo).
          const content = everyNode(next!.tree!).filter((n) => n.k === 'text' || n.k === 'img' || n.k === 'raster');
          const nextRight = content.length ? Math.max(...content.map((n) => (n.k === 'text' && n.inkRight ? n.inkRight : right(n.box)))) : right(nextArea);
            if (bottom(hanging.box) > bottom(own) + 16 && nextArea.y < bottom(hanging.box) && nextRight <= hanging.box.x + 1) {
            tree = { ...(rest as Extract<LayoutNode, { k: 'box' }>), k: 'box', kids: [rest, next!.tree!, hanging], layout: { display: 'block', dir: 'row', alignItems: 'normal', justify: 'normal', textAlign: 'left' }, nested: true } as LayoutNode;
            joined = next;
            bi++;
          }
        }
        const area = extent(tree);
        const region = { x: pad.left, y: area.y, w: pageW - pad.left - pad.right, h: area.h };
        const rendered = joined
          ? [await renderColumns([[(tree as Extract<LayoutNode, { k: 'box' }>).kids[0], (tree as Extract<LayoutNode, { k: 'box' }>).kids[1]], [(tree as Extract<LayoutNode, { k: 'box' }>).kids[2]]], region, ctx, [])]
          : await renderRegion([tree], region, ctx);
        // mergeTables lê as métricas do corpo (inlineRow): depois dos awaits,
        // outro documento pode ter trocado o global.
        useBodyMetrics();
        const out = mergeTables(rendered);
        let placed: OutIR[];
        const slide = area.h >= pageH * 0.85;
        if (!cursor) {
          // Primeiro bloco da página: a distância do topo continua exata.
          trimTop(out, pageTop(block.page) + marginTop - area.y);
          placed = withGap(out, Math.max(0, area.y - (pageTop(block.page) + marginTop)));
        } else if (cursor.page !== block.page && (slide || cursor.slide || designedBreak(cursor.page, block, out))) {
          // Slide (bloco do tamanho da página): cada um na sua folha. Página
          // montada com blocos de design (cards, títulos de tópico): a quebra
          // do Studio vale — correndo, o título ficava sozinho no pé da folha
          // e o card dele partia entre duas páginas.
          const top = Math.max(0, area.y - (pageTop(block.page) + marginTop));
          trimTop(out, pageTop(block.page) + marginTop - area.y);
          placed = [{ kind: 'p', runs: [], pageBreakBefore: true, tiny: true }, ...withGap(out, top)];
        } else {
          // Mudou de página no Studio num documento de texto: o conteúdo corre
          // (sem "quebrar página antes" — apagar texto no Word não subia o
          // resto). O vão é a distância do bloco ao topo da página dele — no
          // mínimo uma linha em branco (no topo da folha o Studio não mostra o
          // espaço entre tópicos, e no Word o bloco colava no anterior).
          const gap = cursor.page !== block.page ? Math.max(bodyLine, area.y - (pageTop(block.page) + marginTop)) : area.y - cursor.y;
          const n = blanksFor(gap);
          const blanks: PIR[] = Array.from({ length: n }, () => ({ kind: 'p', runs: [], blank: true }));
          // Vão pequeno (linhas de um quadro, 8px): não é espaço entre tópicos — fica exato.
          placed = n ? [...blanks, ...out] : withGap(out, Math.max(0, gap));
          const lead = placed[0];
          if (!n && cursor.page === block.page && lead !== out[0] && lead?.kind === 'p' && lead.spacer !== undefined) lead.under = page?.bgImage ? 'art' : page?.bgColor ?? 'ffffff';
        }
        // Bloco do tamanho da página (slide): a tabela tem que caber na área
        // útil — encolhe só as linhas sem texto (margens, vãos). Se passar
        // por pouco, o Word joga o resto numa página em branco.
        if (slide) {
          let avail = pageH - marginTop - (inlineNumber ? 4 : Math.max(0, pad.bottom - 20)) - 16;
          // Número da página no pé: o Word não deixa o corpo entrar no
          // rodapé — a área útil acaba em cima dele (capítulos da AKAD
          // 2306e183: o slide cabia na margem mas não acima do "27/138").
          const foot = page?.footer;
          if (foot?.number && !inlineNumber) {
            const footTop = Math.min(foot.number.box.y, foot.text ? foot.text.box.y : foot.number.box.y) - pageTop(block.page);
            if (footTop > pageH / 2) avail = Math.min(avail, footTop - marginTop - 8);
          }
          for (const item of placed) if (item.kind === 't') fitRows(item, avail);
        }
        // Abertura de capítulo (decorOf) corre em parágrafos e tabelas: a
        // última linha da lista ia por baixo da faixa do rodapé no Studio, e
        // no Word passava pra folha seguinte. A última tabela perde o vazio
        // de baixo até o conteúdo acabar acima do rodapé (com a folga do slide).
        const lastTable = art && [...placed].reverse().find((k): k is TIR => k.kind === 't');
        if (art && lastTable) {
          const top = pageTop(block.page);
          const foot = page?.footer;
          const footTop = foot?.number && !inlineNumber ? Math.min(foot.number.box.y, foot.text ? foot.text.box.y : foot.number.box.y) - top : pageH;
          const limit = Math.min(pageH - Math.max(0, pad.bottom - 20) - 16, footTop - 8);
          const content = everyNode(plain).filter((n) => !art.frames.includes(n) && n.box.h < pageH * 0.85);
          const end = Math.max(...content.map((n) => bottom(n.box))) - top;
          shrinkTail(lastTable, end - (limit - 32), true);
        }
        markHeadings(block, placed);
        const ps = allParagraphs(out);
        const target = ps.find((p) => p.heading) ?? ps.find((p) => !p.blank && !p.spacer) ?? ps[0];
        if (target) targets.set(block.blockId, target);
        if (joined) {
          const first = leaves([joined.tree!]).find((l) => l.k === 'text') as Extract<LayoutNode, { k: 'text' }> | undefined;
          const text = first?.paras[0]?.runs.find((r) => r.t)?.t;
          const p = text ? ps.find((q) => q.runs.some((r) => r.kind === 'text' && r.text === text)) : undefined;
          if (p) targets.set(joined.blockId, p);
        }
        body.push(...placed);
        cursor = { page: (joined ?? block).page, y: bottom(area), slide };
      }
    }
    if (!body.length) body.push({ kind: 'p', runs: [] });
    // Fim do documento depois de tabela: o Word põe um parágrafo do corpo que
    // não cabe embaixo de um slide cheio (página em branco no final).
    if (gi === groups.length - 1 && body[body.length - 1]?.kind === 't') body.push({ kind: 'p', runs: [], tiny: true });
    // Guia da Lex: quebra de página + seção contínua (nunca seção "próxima
    // página") quando o fundo muda; só a aba do menu mudou → seção contínua.
    // Depois da capa a próxima seção já começa em página nova (abaixo): a quebra
    // aqui, com a capa cheia até o pé, caía na página seguinte e deixava uma em branco.
    // Próxima seção é capa: ela já começa em página nova (seção "próxima página").
    // (Fundo mudou: a seção seguinte começa em página nova sozinha — ver tipo
    // de seção abaixo. Quebra + seção contínua deixava a 1ª página da seção
    // nova com o cabeçalho da anterior: o título do anexo sumia.)

    const logosHere = headerImages;
    headerImages = [];
    const bgParagraph = (bg: ImageData | null) =>
      bg
        ? new Paragraph({
            // Só segura a âncora do fundo: não pode ocupar altura no cabeçalho.
            spacing: { before: 0, after: 0, line: 240, lineRule: LineRuleType.AUTO },
            run: { size: 2 },
            children: [
              new ImageRun({
                ...(bg.svg ? { type: 'svg', data: bg.svg, fallback: { type: bg.type, data: bg.data } } : { type: bg.type, data: bg.data }),
                transformation: { width: pageW, height: pageH },
                floating: {
                  horizontalPosition: { relative: HorizontalPositionRelativeFrom.PAGE, offset: 0 },
                  verticalPosition: { relative: VerticalPositionRelativeFrom.PAGE, offset: 0 },
                  behindDocument: true,
                  allowOverlap: true,
                  lockAnchor: true,
                },
              } as never),
            ],
          })
        : new Paragraph({ spacing: { before: 0, after: 0, line: 240, lineRule: LineRuleType.AUTO }, run: { size: 2 }, children: [] });
    const decor = decorPages.get(group.pages[0]);
    const decorPage = decor && layout.pages[group.pages[0]];
    const headerBg = bgParagraph(
      decor && decorPage
        ? await ctx.assets.layers(group.pages[0], decor.frames.map((n) => n.id), decor.decor.map((n) => n.id), decorPage.box)
        : await background(group.pages[0]),
    );
    // Fundo de uma página só (abertura de anexo com a faixa grande): se o
    // conteúdo transbordar no Word, a página de transbordo leva o fundo da
    // página seguinte do Studio, não a faixa repetida.
    const firstIdx = group.pages[0];
    const unique = !group.bg.startsWith('cover:') && group.pages.length === 1 && group.bg !== 'none' && !layout.pages.some((p) => p.index !== firstIdx && bgKey(p.index) === group.bg);
    const nextIdx = firstIdx + 1;
    const overflowBg = unique && layout.pages[nextIdx] && !coverPages.has(nextIdx) ? bgParagraph(await background(nextIdx)) : null;

    // Menu de seções no cabeçalho, como tabela, com links pros capítulos.
    let headerDistance = 0;
    let navIR: OutIR[] = [];
    if (nav) {
      headerDistance = Math.max(0, nav.tree.box.y - pageTop(group.pages[0]));
      navIR = await renderRegion([nav.tree], { x: pad.left, y: nav.tree.box.y, w: pageW - pad.left - pad.right, h: nav.tree.box.h }, ctx);
      // Texto em cima das pílulas: linha fixa (frozenLine).
      freezeLines(navIR, true);
    }

    const withFooter = group.pages.find((i) => layout.pages[i]?.footer?.number);
    useBodyMetrics(); // o rodapé já sai pronto aqui (depois de awaits)
    const foot = withFooter !== undefined && !numberInBody.has(gi) ? buildFooter(layout, withFooter, pad, ctx) : buildFooter(layout, -1, pad, ctx);
    pageOffsets ??= withFooter !== undefined ? pageNumbering(layout, withFooter) : null;
    const headerLogos = logosHere.map(({ image, box }) =>
      new Paragraph({
        spacing: { before: 0, after: 0, line: 240, lineRule: LineRuleType.AUTO },
        run: { size: 2 },
        children: [
          new ImageRun({
            ...(image.svg ? { type: 'svg', data: image.svg, fallback: { type: image.type, data: image.data } } : { type: image.type, data: image.data }),
            transformation: { width: Math.round(box.w), height: Math.round(box.h) },
            floating: {
              horizontalPosition: { relative: HorizontalPositionRelativeFrom.PAGE, offset: Math.round(box.x * 9525) },
              verticalPosition: { relative: VerticalPositionRelativeFrom.PAGE, offset: Math.round(box.y * 9525) },
              // Na frente: atrás do texto, o Word desenhava o logo embaixo do fundo do cabeçalho.
              behindDocument: false,
              allowOverlap: true,
              lockAnchor: true,
            },
          } as never),
        ],
      }),
    );
    // Fundo novo começa em página nova: quebra de seção contínua + quebra de
    // página (guia da Lex — seção "próxima página" deixa espaços em branco
    // impossíveis de mexer quando o texto muda).
    if (gi > 0 && groups[gi - 1].bg !== group.bg) {
      const first = body[0];
      if (first?.kind === 'p') first.pageBreakBefore = true;
      else body.unshift({ kind: 'p', runs: [], pageBreakBefore: true, tiny: true });
    }
    sectionsIR.push({ gi, body, nav: navIR, headerBg, overflowBg, headerLogos, foot, marginTop, headerDistance });
  }

  // Indicador só onde algum link aponta (menu, sumário, links do texto).
  const referenced = new Set<string>();
  for (const sec of sectionsIR) {
    for (const p of allParagraphs([...sec.body, ...sec.nav])) {
      for (const r of p.runs) if (r.kind === 'text' && r.run.link && !/^https?:|^mailto:/.test(r.run.link)) referenced.add(r.run.link);
    }
  }
  // Daqui até o fim não há await: nenhum outro documento roda no meio.
  useBodyMetrics();
  linkTargets = new Set();
  roundShapes = [];
  roundDepth = 0;
  pageRoom = meta.pageHeightPx * 0.85;
  shaded = 0;
  for (const id of referenced) {
    const p = targets.get(id);
    if (!p) continue;
    p.bookmark = bookmarkName(id);
    linkTargets.add(id);
  }

  const sections: ISectionOptions[] = sectionsIR.map((sec) => {
    const headerChildren: (Paragraph | Table)[] = [sec.headerBg, ...sec.headerLogos];
    const overflowChildren: (Paragraph | Table)[] | null = sec.overflowBg ? [sec.overflowBg] : null;
    const atTop = sec.foot.atTop;
    if (atTop) {
      headerChildren.push(...atTop.blocks());
      overflowChildren?.push(...atTop.blocks());
    }
    if (sec.nav.length) {
      inHeader = true;
      const navBlocks = toBlocks(sec.nav);
      headerChildren.push(...navBlocks);
      if (navBlocks[navBlocks.length - 1] instanceof Table) headerChildren.push(toParagraph(spacer(0.5)));
      if (overflowChildren) {
        const again = toBlocks(sec.nav);
        overflowChildren.push(...again);
        if (again[again.length - 1] instanceof Table) overflowChildren.push(toParagraph(spacer(0.5)));
      }
      inHeader = false;
    }
    return {
      properties: {
        type: SectionType.CONTINUOUS,
        ...(overflowChildren ? { titlePage: true } : {}),
        page: {
          size: { width: tw(pageW), height: tw(pageH) },
          margin: {
            top: tw(sec.marginTop),
            right: tw(pad.right),
            // Folga de 20px acima do rodapé: a quebra de página já segue a do
            // Studio, então essa área só absorve a diferença de métrica do
            // Word (página do Studio cheia até a margem transbordava por pouco).
            // O Word nunca deixa o corpo invadir o rodapé.
            bottom: tw(Math.min(Math.max(0, pad.bottom - 20), coverBottom.get(sec.gi) ?? pad.bottom)),
            left: tw(pad.left),
            header: tw(atTop ? (sec.nav.length ? Math.min(atTop.top, sec.headerDistance) : atTop.top) : sec.headerDistance),
            footer: tw(sec.foot.distance),
          },
        },
      },
      // Com transbordo: cabeçalho de primeira página = fundo da página do
      // Studio; demais páginas da seção = fundo da página seguinte.
      headers: overflowChildren
        ? { first: new Header({ children: headerChildren }), default: new Header({ children: overflowChildren }) }
        : { default: new Header({ children: headerChildren }) },
      footers: overflowChildren ? { first: sec.foot.footer, default: sec.foot.footer } : { default: sec.foot.footer },
      children: toBlocks(separate(joinTight(sec.body)), true),
    };
  });

  const body = { font: bodyFamily, size: Number(bodySizeHalf) };
  // Normal com a entrelinha do corpo ("pelo menos": cresce se aumentarem a fonte).
  const bodyFace = fonts.resolve(bodyFamily, 400, false);
  const normalLine = lineOf({ lineHeight: bodyLine, fontSize: Number(bodySizeHalf) / 1.5, align: 'left', runs: [] }, bodyFace)!;
  const doc = new Document({
    features: { updateFields: false },
    numbering: {
      config: [
        {
          reference: 'clauses',
          levels: Array.from({ length: CLAUSE_LEVELS }, (_, level) => ({
            level,
            // Sem estilo: caminho 1.2.3 (isLgl força decimal mesmo sob um nível em romano).
            // Com estilo: só o contador do nível, no formato do Studio.
            format: CLAUSE_FORMATS[ctx.clauseFormats[level] ?? ''] ?? LevelFormat.DECIMAL,
            text: ctx.clauseFormats[level] ? `%${level + 1}` : Array.from({ length: level + 1 }, (_, i) => `%${i + 1}`).join('.'),
            isLegalNumberingStyle: !ctx.clauseFormats[level],
            suffix: LevelSuffix.NOTHING,
            alignment: AlignmentType.LEFT,
            // Sem recuo: o estilo "Parágrafo da Lista" põe 1,27 cm, que
            // empurrava o número pra fora do selo (cortava no Windows).
            style: { paragraph: { indent: { left: 0, hanging: 0 } } },
          })),
        },
        ...[...ctx.lists.entries()].map(([key, l]) => ({
          reference: `list:${key}`,
          levels: [{
            level: 0,
            format: { lowerRoman: LevelFormat.LOWER_ROMAN, upperRoman: LevelFormat.UPPER_ROMAN, lowerLetter: LevelFormat.LOWER_LETTER, upperLetter: LevelFormat.UPPER_LETTER, decimal: LevelFormat.DECIMAL }[l.format],
            text: `${l.before}%1${l.after}`,
            suffix: l.suffix === 'space' ? LevelSuffix.SPACE : LevelSuffix.NOTHING,
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 0, hanging: 0 } } },
          }],
        })),
        {
          reference: 'bullet',
          levels: Array.from({ length: 9 }, (_, level) => ({
            level,
            format: LevelFormat.BULLET,
            text: level % 2 ? '◦' : '•',
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 360 * (level + 1), hanging: 240 } } },
          })),
        },
        {
          // Lista numerada do Figma: formatos do Studio por nível (text-builder.ts, ORDERED_STYLES).
          reference: 'figma-ordered',
          levels: Array.from({ length: 9 }, (_, level) => ({
            level,
            format: [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN][level % 3],
            text: `%${level + 1}.`,
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 360 * (level + 1), hanging: 300 } } },
          })),
        },
        {
          reference: 'decimal',
          levels: Array.from({ length: 9 }, (_, level) => ({
            level,
            format: level === 1 ? LevelFormat.LOWER_LETTER : LevelFormat.DECIMAL,
            text: level === 1 ? `%${level + 1})` : `%${level + 1}.`,
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 360 * (level + 1), hanging: 300 } } },
          })),
        },
      ],
    },
    styles: {
      default: {
        // Normal = fonte/tamanho mais usados no documento: texto novo digitado no Word já sai certo.
        document: {
          run: { font: body.font, size: body.size },
          paragraph: { spacing: { after: 0, line: normalLine.value, lineRule: LineRuleType.AUTO } },
        },
        // Títulos só marcam a estrutura (navegação, sumário); a aparência vem dos próprios trechos.
        heading1: { run: { font: body.font, size: body.size, color: undefined }, paragraph: { spacing: { before: 0, after: 0 } } },
        heading2: { run: { font: body.font, size: body.size }, paragraph: { spacing: { before: 0, after: 0 } } },
        heading3: { run: { font: body.font, size: body.size }, paragraph: { spacing: { before: 0, after: 0 } } },
      },
    },
    sections,
  });
  return { doc, used: ctx.used, pageOffsets, rounds: roundShapes };
};
