/**
 * The one entry point a renderer calls: a placed shape's text, as blocks or as nodes.
 *
 * Resolving, laying out and emitting are three files, each testable on its own; this joins them.
 */

import {
  APPROXIMATE_FACE_RULES,
  createCanvasMeasurer,
  createFaceBoxProbe,
  faceRules,
  hasFaceRules,
  type FaceBoxProbe,
  type FaceRules,
  type RunFont,
  type TextMeasurer,
} from '@pptx-studio/text';
import type { ListStyle } from '@pptx-studio/model';

import { RenderError } from '../errors.js';
import type { SvgNode } from '../node.js';
import type { PlacedCell, PlacedTable } from '../table/layout.js';
import { EMU_PER_POINT, type Box } from '../transform.js';
import type { Placed } from '../layout.js';

import { textNodes } from './emit.js';
import { layoutText, type TextBlock } from './layout.js';
import { askedFamily } from './pieces.js';
import { resolveText } from './resolve.js';

/** How a caller supplies the three things text drawing cannot invent. */
export interface TextOptions {
  /** `p:defaultTextStyle`, the cascade's seventh source. */
  readonly defaultTextStyle?: ListStyle | undefined;
  /** Defaults to one over `OffscreenCanvas`, which needs a browser or a Worker. */
  readonly measurer?: TextMeasurer | undefined;
  readonly faceBox?: FaceBoxProbe | undefined;
  /**
   * What to do about a typeface whose rules nobody measured.
   *
   * Defaults to Arial's, because a renderer that refused to draw an underline on
   * an unmeasured face would refuse most decks. A caller that wants the
   * diagnostic passes `faceRules` itself and handles the throw.
   */
  readonly rulesFor?: ((typeface: string) => FaceRules) | undefined;
  /**
   * The CSS `font-family` a run is drawn in.
   *
   * Defaults to the run's own family, quoted, which is right where the caller
   * measures through that same name; a caller that measured in another face
   * names it here so the markup says what was drawn.
   */
  readonly cssFamilyFor?: ((font: RunFont) => string) | undefined;
}

/** Arial's rules for anything unmeasured, which is what a renderer wants. */
export function approximateRules(typeface: string): FaceRules {
  return hasFaceRules(typeface) ? faceRules(typeface) : APPROXIMATE_FACE_RULES;
}

/** Everything drawing needs, made once per slide rather than once per shape. */
export interface TextEngine {
  readonly defaultTextStyle: ListStyle | undefined;
  readonly measurer: TextMeasurer;
  readonly faceBox: FaceBoxProbe;
  readonly rulesFor: (typeface: string) => FaceRules;
  readonly cssFamilyFor: (font: RunFont) => string;
}

/**
 * The measurer and the probe, made once and not before they are needed.
 *
 * Once, because both hold a canvas context and a hundred-shape slide making a
 * hundred of them is a hundred allocations for one measurement each. Not before,
 * because a slide with no text at all must render where there is no
 * `OffscreenCanvas` - in Node, or in a test that only wants geometry.
 */
export function createTextEngine(options: TextOptions = {}): TextEngine {
  let measurer = options.measurer;
  let faceBox = options.faceBox;
  return {
    defaultTextStyle: options.defaultTextStyle,
    get measurer(): TextMeasurer {
      measurer ??= createCanvasMeasurer();
      return measurer;
    },
    get faceBox(): FaceBoxProbe {
      faceBox ??= createFaceBoxProbe();
      return faceBox;
    },
    rulesFor: options.rulesFor ?? approximateRules,
    cssFamilyFor: options.cssFamilyFor ?? askedFamily,
  };
}

/** One block of a placed shape's text: its only one, or a table cell's. */
export interface PlacedText {
  readonly block: TextBlock;
  /** What it is laid out in, on the slide in EMU: the shape's own box, or the cell's. */
  readonly box: Box;
  /** The table cell it is the text of. */
  readonly cell: PlacedCell | null;
}

/**
 * A table's blocks in the order PowerPoint paints them: row by row, the right one first (C11,
 * `texts`).
 */
function cellBlocks(
  { cells, table }: PlacedTable,
  { shape, frame }: Placed,
): readonly PlacedText[] {
  const along = table.props?.rtl === true ? 1 : -1;
  return cells
    .toSorted((a, b) => a.row - b.row || (a.col - b.col) * along)
    .map((cell) => {
      if (cell.text === null) {
        throw new RenderError(
          'RENDER_TABLE_TEXT',
          'a table laid out without a text engine has no text to give',
          shape.name,
        );
      }
      const box = { ...cell.box, x: frame.x + cell.box.x, y: frame.y + cell.box.y };
      return { block: cell.text, box, cell };
    });
}

/** Every block of a placed shape's text, in the order they are painted. */
export function textBlocksOf(placed: Placed, engine: TextEngine): readonly PlacedText[] {
  const { table, frame } = placed;
  if (table !== null) return cellBlocks(table, placed);
  const resolved = resolveText(placed, engine.defaultTextStyle);
  if (resolved === null) return [];
  const block = layoutText(resolved, {
    widthPt: frame.cx / EMU_PER_POINT,
    heightPt: frame.cy / EMU_PER_POINT,
    rot: frame.rot,
    flipH: frame.flipH,
    flipV: frame.flipV,
    measurer: engine.measurer,
    faceBox: engine.faceBox,
    rulesFor: engine.rulesFor,
    cssFamilyFor: engine.cssFamilyFor,
  });
  return [{ block, box: { x: frame.x, y: frame.y, cx: frame.cx, cy: frame.cy }, cell: null }];
}

/** The text of a placed shape, as sibling groups of its geometry: one, or one to a table's cell. */
export function shapeTextNodes(placed: Placed, engine: TextEngine): readonly SvgNode[] {
  const { cNvPrId, name } = placed.shape;
  return textBlocksOf(placed, engine).flatMap(({ block, box, cell }) =>
    textNodes(block, box, {
      'data-text': String(cNvPrId),
      ...(cell === null ? {} : { 'data-cell': `${String(cell.row)},${String(cell.col)}` }),
      ...(name === '' ? {} : { 'data-name': name }),
    }),
  );
}
