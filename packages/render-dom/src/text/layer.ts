/**
 * The HTML text layer: the `TextBlock` the SVG draws, as real text nodes.
 *
 * Selection, an IME, bidi and a screen reader all work on it. ADR 0034.
 */

import {
  element,
  highlightNodes,
  ruleNodes,
  type SvgElement,
  type TextBlock,
  type TextLine,
  type TextPiece,
  type UprightGlyph,
} from '@pptx-studio/render-svg';
import { toCss, type Rgba } from '@pptx-studio/paint';

import { RenderDomError } from '../errors.js';
import { createNode } from '../mount.js';

/** A slide's size in points, which is what a block's coordinates are in. */
export interface LayerSize {
  readonly widthPt: number;
  readonly heightPt: number;
}

/** A table's cell, by the row and the column of the grid it starts at. */
export interface CellPlace {
  readonly row: number;
  readonly col: number;
}

/** One shape's text or one cell's, with the box it is drawn in. */
export interface LayerBlock {
  readonly block: TextBlock;
  /** The shape's frame or the cell's, in points on the slide. */
  readonly leftPt: number;
  readonly topPt: number;
  readonly widthPt: number;
  readonly heightPt: number;
  /** `p:cNvPr/@id`, so a caller can find the element for a shape. */
  readonly cNvPrId: number;
  readonly name?: string | undefined;
  /** The cell it is the text of, in a table. */
  readonly cell?: CellPlace | null | undefined;
}

export interface TextLayerOptions {
  readonly document?: Document | undefined;
  /** CSS pixels per point. One transform, never a re-layout. */
  readonly scale?: number | undefined;
  /** Let the layer take pointer events. Off by default: the SVG hit-tests. */
  readonly interactive?: boolean | undefined;
}

export interface MountedTextLayer {
  readonly root: HTMLElement;
  /** The element holding one shape's text, or that of one cell of a table. */
  element(cNvPrId: number, cell?: CellPlace): HTMLElement | null;
  /** Rescale without re-laying anything out. */
  resize(scale: number): void;
  unmount(): void;
}

/** Rounded to three decimals, as `render-svg` rounds every number it writes. */
function px(value: number): string {
  return `${String(Math.round(value * 1000) / 1000)}px`;
}

/**
 * Put an element's corner at a point by a transform alone, turned about its middle by default.
 *
 * A browser rounds the place `left` and `top` give a line of text, or anything transformed, to
 * whole pixels, so neither says anything here. ADR 0067.
 */
function place(style: CSSStyleDeclaration, leftPt: number, topPt: number, turnDeg = 0): void {
  style.position = 'absolute';
  style.left = '0';
  style.top = '0';
  const turn = turnDeg === 0 ? '' : ` rotate(${String(turnDeg)}deg)`;
  style.transform = `translate(${px(leftPt)}, ${px(topPt)})${turn}`;
}

/** Through `toCss`, because `Rgba` channels are 0..1 and not bytes. */
function css(color: Rgba | null): string {
  return color === null ? 'inherit' : toCss(color);
}

/**
 * What the SVG paints behind or over a line's text, as the same nodes in the same places.
 *
 * The nodes are in the block's coordinates, so their `<svg>` starts where the block does.
 */
function paintElement(
  document: Document,
  nodes: readonly SvgElement[],
  line: TextLine,
): HTMLElement | SVGElement {
  const el = createNode(
    document,
    element('svg', { 'aria-hidden': 'true', width: 1, height: 1 }, nodes),
  ) as SVGElement;
  const { style } = el;
  place(style, -line.leftPt, -line.topPt);
  style.overflow = 'visible';
  style.pointerEvents = 'none';
  return el;
}

/** A piece's text and how it looks, wherever it goes. */
function pieceElement(document: Document, piece: TextPiece): HTMLElement {
  const el = document.createElement('span');
  const style = el.style;
  style.fontFamily = piece.cssFamily;
  style.fontSize = px(piece.font.sz / 100);
  if (piece.font.bold === true) style.fontWeight = 'bold';
  if (piece.font.italic === true) style.fontStyle = 'italic';
  if (!piece.kerned) style.fontKerning = 'none';
  if (piece.letterSpacingPt !== 0) style.letterSpacing = px(piece.letterSpacingPt);
  if (piece.wordSpacingPt !== 0) style.wordSpacing = px(piece.wordSpacingPt);
  style.color = css(piece.color);
  el.textContent = piece.text;
  return el;
}

/** A baseline in a line: where it starts along it, and how far it lies below the line's top. */
interface Baseline {
  readonly leftPt: number;
  readonly dropPt: number;
  /** From the baseline to the line's bottom, which a selection covers with the rest. */
  readonly belowPt: number;
  /** Degrees the inlines are turned by, about the pen. */
  readonly turnDeg?: number;
}

/**
 * Inline elements on one baseline, whatever faces they are in.
 *
 * An empty box holds the baseline down, a whole number of pixels and taller than any glyph beside it.
 * Those have `line-height: 0`, so no face's own box, which a browser rounds, moves it. ADR 0067.
 */
function baselineElement(
  document: Document,
  inlines: readonly HTMLElement[],
  pieces: readonly TextPiece[],
  { leftPt, dropPt, belowPt, turnDeg }: Baseline,
): HTMLElement {
  const reachPt = Math.ceil(Math.max(dropPt, ...pieces.map(({ font }) => font.sz / 100)));
  const strut = document.createElement('span');
  strut.style.display = 'inline-block';
  strut.style.height = px(reachPt + belowPt);
  strut.style.verticalAlign = px(-belowPt);
  const el = document.createElement('div');
  const { style } = el;
  place(style, leftPt, dropPt - reachPt, turnDeg);
  style.transformOrigin = `0 ${px(reachPt)}`;
  el.append(strut, ...inlines);
  return el;
}

/** Pieces beside each other, from where the first of them starts. */
function flowElements(document: Document, pieces: readonly TextPiece[]): readonly HTMLElement[] {
  let penPt = pieces[0]?.leftPt ?? 0;
  return pieces.map((piece) => {
    const el = pieceElement(document, piece);
    const { style } = el;
    // A piece moves the pen only where it does not start where the last one ended.
    const gap = px(piece.leftPt - penPt);
    if (gap !== '0px') style.marginLeft = gap;
    if (piece.risePt !== 0) {
      style.display = 'inline-block';
      style.transform = `translateY(${px(-piece.risePt)})`;
    }
    penPt = piece.leftPt + piece.widthPt;
    return el;
  });
}

/** One glyph stood upright inside a turned line, a quarter back from it. */
function uprightElement(document: Document, piece: TextPiece, glyph: UprightGlyph): HTMLElement {
  const inline = pieceElement(document, piece);
  inline.textContent = glyph.text;
  const pen = { leftPt: glyph.alongPt, dropPt: glyph.acrossPt, belowPt: 0, turnDeg: -90 };
  return baselineElement(document, [inline], [piece], pen);
}

function lineElement(document: Document, line: TextLine): HTMLElement {
  const dropPt = line.baselinePt - line.topPt;
  const belowPt = line.heightPt - dropPt;
  const el = document.createElement('div');
  const style = el.style;
  place(style, line.leftPt, line.topPt);
  style.width = px(line.widthPt);
  style.height = px(line.heightPt);
  // Everything on a line is positioned, so it is painted in this order.
  if (line.highlights.length > 0) {
    el.appendChild(paintElement(document, highlightNodes(line), line));
  }
  for (const pieces of [line.bullet, line.pieces]) {
    for (const piece of pieces) {
      el.append(...piece.upright.map((glyph) => uprightElement(document, piece, glyph)));
    }
    const flowing = pieces.filter(({ upright }) => upright.length === 0);
    const [first] = flowing;
    if (first === undefined) continue;
    const baseline = { leftPt: first.leftPt, dropPt, belowPt };
    el.appendChild(baselineElement(document, flowElements(document, flowing), flowing, baseline));
  }
  if (line.rules.length > 0) el.appendChild(paintElement(document, ruleNodes(line), line));
  return el;
}

const cellKey = ({ row, col }: CellPlace): string => `${String(row)},${String(col)}`;

function blockElement(document: Document, entry: LayerBlock): HTMLElement {
  const el = document.createElement('div');
  const style = el.style;
  place(style, entry.leftPt, entry.topPt, entry.block.turnDeg);
  style.width = px(entry.widthPt);
  style.height = px(entry.heightPt);
  el.setAttribute('data-text', String(entry.cNvPrId));
  if (entry.cell) el.setAttribute('data-cell', cellKey(entry.cell));
  if (entry.name !== undefined && entry.name !== '') el.setAttribute('data-name', entry.name);
  for (const line of entry.block.lines) el.appendChild(lineElement(document, line));
  return el;
}

/**
 * Mount a text layer into a host, over a slide of `size` points. The host is emptied first.
 *
 * The layer is sized in points and scaled with one transform: font metrics are not linear in point
 * size, so a layout per zoom would change its line breaks as the user zoomed.
 */
export function mountTextLayer(
  host: Element,
  blocks: readonly LayerBlock[],
  size: LayerSize,
  options: TextLayerOptions = {},
): MountedTextLayer {
  if (host === null || typeof host !== 'object' || typeof host.appendChild !== 'function') {
    throw new RenderDomError('RENDER_DOM_NO_HOST', 'mountTextLayer needs an element to build into');
  }
  const document = options.document ?? host.ownerDocument;
  if (document === null || document === undefined) {
    throw new RenderDomError('RENDER_DOM_NO_DOCUMENT', 'the host element has no ownerDocument');
  }

  const root = document.createElement('div');
  const style = root.style;
  // Whatever else the page's own text inherits would move what the layout has set.
  style.all = 'initial';
  style.direction = 'ltr';
  style.color = 'inherit';
  style.visibility = 'inherit';
  style.fontSize = '0';
  style.lineHeight = '0';
  style.whiteSpace = 'pre';
  style.position = 'absolute';
  style.left = '0';
  style.top = '0';
  style.width = px(size.widthPt);
  style.height = px(size.heightPt);
  style.transformOrigin = '0 0';
  style.pointerEvents = options.interactive === true ? 'auto' : 'none';
  root.setAttribute('data-role', 'text-layer');

  const keyOf = (cNvPrId: number, cell: CellPlace | null | undefined): string =>
    `${String(cNvPrId)} ${cell ? cellKey(cell) : ''}`;
  const elements = new Map<string, HTMLElement>();
  for (const entry of blocks) {
    if (entry.block.lines.length === 0) continue;
    const el = blockElement(document, entry);
    elements.set(keyOf(entry.cNvPrId, entry.cell), el);
    root.appendChild(el);
  }

  const apply = (scale: number): void => {
    style.transform = scale === 1 ? '' : `scale(${String(scale)})`;
  };
  apply(options.scale ?? 1);
  host.replaceChildren(root);

  return {
    root,
    element(cNvPrId: number, cell?: CellPlace): HTMLElement | null {
      return elements.get(keyOf(cNvPrId, cell)) ?? null;
    },
    resize(scale: number): void {
      apply(scale);
    },
    unmount(): void {
      root.remove();
    },
  };
}
