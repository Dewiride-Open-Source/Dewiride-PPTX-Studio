/**
 * A body's paragraphs as lines: broken, spaced, aligned in their column and given a baseline.
 *
 * Nothing here knows where the block goes; `layout.ts` turns and anchors it. A table sets a cell's
 * lines before its row has a height, so the two steps are separate.
 */

import {
  autofitAdvance,
  baselineDrop,
  bulletLayout,
  CENTRED_SPLIT,
  cssFamily,
  frameAxes,
  lastLineHeight,
  NATURAL_LINE_FACTOR,
  paragraphSpace,
  scriptSlotOf,
  sharedSplit,
  stackedPen,
  strikeRules,
  toCodePoints,
  underlineRules,
  uprightPen,
  wordArtCell,
  wrapText,
  type DrawnRule,
  type FaceBox,
  type FaceBoxProbe,
  type FaceRules,
  type LineBox,
  type RunFont,
  type ScriptSlot,
  type TextMeasurer,
  type VerticalText,
} from '@pptx-studio/text';
import type { Rgba } from '@pptx-studio/paint';

import { RenderError } from '../errors.js';

import type {
  ResolvedFrame,
  ResolvedParagraph,
  ResolvedRun,
  ResolvedSegment,
  ResolvedText,
} from './resolve.js';

/** One stretch of characters drawn in one font at one place. */
export interface TextPiece {
  /** The characters as the file has them, before `@cap`. */
  readonly source: string;
  /** The characters to draw, after `@cap` has been applied. */
  readonly text: string;
  readonly font: RunFont;
  /** The CSS `font-family` value, computed once so two emitters cannot differ. */
  readonly cssFamily: string;
  readonly color: Rgba | null;
  readonly highlight: Rgba | null;
  /** Points from the line's own left edge. */
  readonly leftPt: number;
  readonly widthPt: number;
  /** Points above the line's baseline; a subscript is negative. */
  readonly risePt: number;
  /** The rules this piece draws, already placed. */
  readonly rules: readonly PieceRule[];
  /** The glyphs of a piece that stands upright or stacked, each placed alone in place of `text`. */
  readonly upright: readonly UprightGlyph[];
}

/** One glyph stood upright inside a turned line, in the line's coordinates. */
export interface UprightGlyph {
  readonly text: string;
  /** The glyph's alphabetic baseline, from the line's own left edge. */
  readonly alongPt: number;
  /** The glyph's own x origin, from the line's own top edge. */
  readonly acrossPt: number;
}

/** One drawn rule, in points from the line's left edge and its baseline. */
export interface PieceRule {
  readonly leftPt: number;
  readonly widthPt: number;
  /** The rule's top edge below the baseline; a strikethrough's is negative. */
  readonly topPt: number;
  readonly thickness: number;
  readonly pattern: DrawnRule['pattern'];
  readonly wavy: boolean;
}

export interface TextLine {
  /**
   * The paragraph's bullet, on its first line only, placed from the line's own left edge: left of
   * it as a rule, and as far from the text under every alignment (T15).
   */
  readonly bullet: readonly TextPiece[];
  /** Points from the frame's top-left corner, before the block is turned. */
  readonly topPt: number;
  readonly heightPt: number;
  /** The baseline, from the same corner; the middle, where every piece is centred on it (T15). */
  readonly baselinePt: number;
  readonly leftPt: number;
  readonly widthPt: number;
  /** The largest size on the line, which is what its box follows. */
  readonly sizePt: number;
  /** Extra advance on every space, in points, from a justifying alignment. */
  readonly wordSpacingPt: number;
  readonly pieces: readonly TextPiece[];
}

/** What setting a line asks for: widths, face boxes, and how a face is ruled and named. */
export interface LineTools {
  readonly measurer: TextMeasurer;
  readonly faceBox: FaceBoxProbe;
  /** The rules for a typeface, so a caller decides what an unmeasured one gets. */
  readonly rulesFor: (typeface: string) => FaceRules;
  /** The CSS `font-family` a piece is drawn in. */
  readonly cssFamilyFor: (font: RunFont) => string;
}

/** A body's lines in the order read, from the top of their own block and the left of its column. */
export interface SetText {
  readonly lines: readonly TextLine[];
  /** The block's height across its lines: what a table row must hold, and what an anchor moves. */
  readonly heightPt: number;
}

/** The run's own family, quoted: what a renderer that draws where it measured says. */
export function askedFamily(font: RunFont): string {
  return cssFamily(font.family);
}

/** A superscript or subscript is drawn at two thirds of the size it asked for. */
export const SHIFT_SIZE_RATIO = 2 / 3;

/** `cap="small"` draws the uppercased lowercase at four fifths of the size. */
export const SMALL_CAPS_RATIO = 0.8;

/** The width under `wrap="none"`: past any line, since `wrapText` refuses an infinite one. */
const UNWRAPPED_WIDTH_PT = 1e6;

/** The alignments that stretch a line to the full column width. */
const JUSTIFYING = new Set(['just', 'justLow', 'dist', 'thaiDist']);

/** The one alignment that stretches the last line of a paragraph too. */
const JUSTIFIES_LAST = new Set(['dist']);

/** The characters a run draws, and the size each stretch is drawn at. */
interface CapStretch {
  readonly text: string;
  readonly sizeRatio: number;
}

/** `@cap` applied to a run's text: `small` draws only what was lowercase at four fifths. */
export function capStretches(text: string, caps: string | undefined): readonly CapStretch[] {
  if (caps === undefined || caps === 'none') return [{ text, sizeRatio: 1 }];
  if (caps === 'all') return [{ text: text.toUpperCase(), sizeRatio: 1 }];
  const out: CapStretch[] = [];
  for (const char of text) {
    const upper = char.toUpperCase();
    const ratio = upper !== char ? SMALL_CAPS_RATIO : 1;
    const last = out.at(-1);
    if (last !== undefined && last.sizeRatio === ratio) {
      out[out.length - 1] = { text: last.text + upper, sizeRatio: ratio };
    } else out.push({ text: upper, sizeRatio: ratio });
  }
  return out.length === 0 ? [{ text: '', sizeRatio: 1 }] : out;
}

/** The font a piece is actually set in, after `@cap` and `@baseline`. */
function pieceFont(run: ResolvedRun, sizeRatio: number): RunFont {
  const shift = run.baseline === 0 ? 1 : SHIFT_SIZE_RATIO;
  return { ...run.font, sz: run.font.sz * sizeRatio * shift };
}

/** The characters of a segment, as one string, with a map back to the runs. */
interface Cell {
  readonly run: ResolvedRun;
  readonly sizeRatio: number;
  readonly text: string;
  /** `text` by code point, because `wrapText` returns code point indices. */
  readonly points: readonly string[];
  readonly source: string;
}

function cellsOf(segment: ResolvedSegment): readonly Cell[] {
  const out: Cell[] = [];
  for (const run of segment.runs) {
    for (const stretch of capStretches(run.text, run.caps)) {
      if (stretch.text.length === 0) continue;
      out.push({
        run,
        sizeRatio: stretch.sizeRatio,
        text: stretch.text,
        points: toCodePoints(stretch.text),
        source: run.text,
      });
    }
  }
  return out;
}

/**
 * The measurer over ranges of a segment's text.
 *
 * A range across a run boundary is measured as its parts, so it lacks the one kern pair that
 * PowerPoint keeps across the boundary (T8).
 */
function rangeMeasurer(
  cells: readonly Cell[],
  measurer: TextMeasurer,
): { text: string; measure: (from: number, to: number) => number } {
  const text = cells.map((cell) => cell.text).join('');
  const starts: number[] = [];
  let at = 0;
  for (const cell of cells) {
    starts.push(at);
    at += cell.points.length;
  }
  return {
    text,
    measure(from: number, to: number): number {
      let width = 0;
      cells.forEach((cell, index) => {
        const start = starts[index] ?? 0;
        const end = start + cell.points.length;
        const lo = Math.max(from, start);
        const hi = Math.min(to, end);
        if (hi <= lo) return;
        width += measurer.measure(
          cell.points.slice(lo - start, hi - start).join(''),
          pieceFont(cell.run, cell.sizeRatio),
        ).width;
      });
      return width;
    },
  };
}

/**
 * Characters of one font as the pieces they are drawn in.
 *
 * One, unless the frame stands its East Asian glyphs upright: each of those has a pen of its own,
 * so it cannot share a piece with the Latin beside it.
 */
function byScript(points: readonly string[], split: boolean): readonly (readonly string[])[] {
  if (!split) return [points];
  const out: string[][] = [];
  let slot: ScriptSlot | null = null;
  for (const point of points) {
    const here = scriptSlotOf(point.codePointAt(0) ?? 0);
    const last = out.at(-1);
    if (last === undefined || here !== slot) out.push([point]);
    else last.push(point);
    slot = here;
  }
  return out;
}

/** A piece whose characters all sit in the `a:ea` slot, so all stand upright. */
function standsUpright(text: string): boolean {
  const first = text.codePointAt(0);
  return first !== undefined && scriptSlotOf(first) === 'ea';
}

/** The pieces of one line, positioned from its own left edge. */
function piecesOf(
  cells: readonly Cell[],
  from: number,
  to: number,
  measure: (from: number, to: number) => number,
  { rulesFor, cssFamilyFor }: LineTools,
  splitScripts: boolean,
): { pieces: readonly TextPiece[]; widthPt: number; sizePt: number } {
  const pieces: TextPiece[] = [];
  let leftPt = 0;
  let sizePt = 0;
  let at = 0;
  for (const cell of cells) {
    const start = at;
    const end = at + cell.points.length;
    at = end;
    const cellLo = Math.max(from, start);
    const cellHi = Math.min(to, end);
    if (cellHi <= cellLo) continue;
    const font = pieceFont(cell.run, cell.sizeRatio);
    const sizeOfPiece = font.sz / 100;
    const faces = rulesFor(font.family);
    const drawn = [
      ...underlineRules(cell.run.underline, sizeOfPiece, faces),
      ...strikeRules(cell.run.strike, sizeOfPiece, faces),
    ];
    let lo = cellLo;
    for (const points of byScript(
      cell.points.slice(cellLo - start, cellHi - start),
      splitScripts,
    )) {
      const text = points.join('');
      const hi = lo + points.length;
      const widthPt = measure(lo, hi);
      pieces.push({
        source: cell.source,
        text,
        font,
        cssFamily: cssFamilyFor(font),
        color: cell.run.color,
        highlight: cell.run.highlight,
        leftPt,
        widthPt,
        risePt: ((cell.run.baseline / 100000) * cell.run.font.sz) / 100,
        rules: placeRules(drawn, text, cell.run.underline, lo, hi, measure),
        upright: [],
      });
      leftPt += widthPt;
      lo = hi;
    }
    // The line box follows the largest size on the line, whatever the order,
    // and a shifted or small-capped run is measured at the size it asked for.
    sizePt = Math.max(sizePt, cell.run.font.sz / 100);
  }
  return { pieces, widthPt: leftPt, sizePt };
}

/** The stretches a rule runs under: `words` drops every space, any other the trailing ones. */
function ruleStretches(
  text: string,
  underline: string | undefined,
): readonly (readonly [number, number])[] {
  if (underline === 'words') {
    const out: [number, number][] = [];
    let start: number | null = null;
    for (let i = 0; i < text.length; i += 1) {
      const isSpace = text[i] === ' ';
      if (!isSpace && start === null) start = i;
      if (isSpace && start !== null) {
        out.push([start, i]);
        start = null;
      }
    }
    if (start !== null) out.push([start, text.length]);
    return out;
  }
  // U+0020 only, scanned from the end so a long run of spaces costs one pass. ADR 0058.
  let end = text.length;
  while (end > 0 && text.charCodeAt(end - 1) === 0x20) end -= 1;
  return end === 0 ? [] : [[0, end]];
}

/** Every rule of a piece, placed over the characters it actually covers. */
function placeRules(
  drawn: readonly DrawnRule[],
  text: string,
  underline: string | undefined,
  lo: number,
  hi: number,
  measure: (from: number, to: number) => number,
): readonly PieceRule[] {
  if (drawn.length === 0) return [];
  const out: PieceRule[] = [];
  for (const [from, to] of ruleStretches(text, underline)) {
    const leftPt = measure(lo, lo + from);
    const widthPt = measure(lo + from, Math.min(lo + to, hi));
    for (const rule of drawn) {
      out.push({
        leftPt,
        widthPt,
        topPt: rule.top,
        thickness: rule.thickness,
        pattern: rule.pattern,
        wavy: rule.wavy,
      });
    }
  }
  return out;
}

/** Where a line starts in its column, in points; the spaces it ends with hang past the edge (T8). */
export function alignOffset(align: string, columnWidthPt: number, anchorWidthPt: number): number {
  if (align === 'ctr') return (columnWidthPt - anchorWidthPt) / 2;
  if (align === 'r') return columnWidthPt - anchorWidthPt;
  return 0;
}

/** Whether this alignment stretches this line to the full column. */
export function stretches(align: string, lastLine: boolean): boolean {
  if (!JUSTIFYING.has(align)) return false;
  return JUSTIFIES_LAST.has(align) || !lastLine;
}

/** The cell each code point of a segment is stacked in, which is its own run's (ADR 0040). */
function stackedCells(cells: readonly Cell[], faceBox: FaceBoxProbe): readonly number[] {
  const out: number[] = [];
  for (const cell of cells) {
    const cellPt = wordArtCell(cell.run.font.sz / 100, faceBox.box(cell.run.font.family));
    for (let at = 0; at < cell.points.length; at += 1) out.push(cellPt);
  }
  return out;
}

/** The code points on one line, and how far its alignment counts them. */
type LineRange = Pick<LineBox, 'start' | 'end' | 'measuredEnd'>;

/** The one line of a segment with no character. */
const NOTHING: LineRange = { start: 0, end: 0, measuredEnd: 0 };

/** One box per column: as many cells as it has room for, breaking inside a word (ADR 0040). */
function stackedBoxes(
  cellsPt: readonly number[],
  firstWidthPt: number,
  widthPt: number,
): readonly LineRange[] {
  if (cellsPt.length === 0) return [NOTHING];
  const out: LineRange[] = [];
  let start = 0;
  let usedPt = 0;
  cellsPt.forEach((cellPt, at) => {
    const availablePt = out.length === 0 ? firstWidthPt : widthPt;
    if (usedPt + cellPt > availablePt && at > start) {
      out.push({ start, end: at, measuredEnd: at });
      start = at;
      usedPt = 0;
    }
    usedPt += cellPt;
  });
  out.push({ start, end: cellsPt.length, measuredEnd: cellsPt.length });
  return out;
}

/** Every glyph of a WordArt line, centred across a square cell of its own (ADR 0040). */
function stoodInColumn(
  pieces: readonly TextPiece[],
  lineCells: readonly number[],
  centrePt: number,
  { measurer, faceBox }: LineTools,
): readonly TextPiece[] {
  let alongPt = 0;
  let at = 0;
  return pieces.map((piece) => {
    if (piece.rules.length > 0) {
      throw new RenderError(
        'RENDER_TEXT_UNSUPPORTED',
        'an underline or strikethrough on a WordArt column is not measured',
        piece.text,
      );
    }
    const sizePt = piece.font.sz / 100;
    const face = faceBox.box(piece.font.family);
    const glyphs: UprightGlyph[] = [];
    for (const glyph of toCodePoints(piece.text)) {
      const advancePt = measurer.measure(glyph, piece.font).width;
      const cellPt = lineCells[at] ?? wordArtCell(sizePt, face);
      at += 1;
      const pen = stackedPen({ sizePt, advancePt, cellPt, centrePt, descent: face.descent });
      glyphs.push({
        text: glyph,
        alongPt: alongPt + pen.alongPt,
        acrossPt: pen.acrossPt,
      });
      alongPt += cellPt;
    }
    return { ...piece, upright: glyphs };
  });
}

/**
 * Pieces centred across a turned line: `a:ea` glyphs stood upright, one pen each, the rest sideways.
 *
 * PowerPoint draws the upright ones from the face's `@` variant, which a browser does not have.
 * ADR 0039, T15.
 */
function centredAcross(
  pieces: readonly TextPiece[],
  centrePt: number,
  { measurer, faceBox }: LineTools,
): readonly TextPiece[] {
  return pieces.map((piece) => {
    const face = faceBox.box(piece.font.family);
    if (!standsUpright(piece.text)) {
      const belowPt = ((face.ascent - face.descent) / 2) * (piece.font.sz / 100);
      return { ...piece, risePt: piece.risePt - belowPt };
    }
    if (piece.rules.length > 0) {
      throw new RenderError(
        'RENDER_TEXT_UNSUPPORTED',
        'an underline or strikethrough on upright East Asian text is not measured',
        piece.text,
      );
    }
    const sizePt = piece.font.sz / 100;
    const glyphs: UprightGlyph[] = [];
    let alongPt = piece.leftPt;
    for (const glyph of toCodePoints(piece.text)) {
      const advancePt = measurer.measure(glyph, piece.font).width;
      const pen = uprightPen({ sizePt, advancePt, centrePt, ideographic: face.ideographic });
      glyphs.push({
        text: glyph,
        alongPt: alongPt + pen.alongPt,
        acrossPt: pen.acrossPt,
      });
      alongPt += advancePt;
    }
    return { ...piece, upright: glyphs };
  });
}

/**
 * The extra advance a justified line puts on each of its spaces.
 *
 * Only the spaces stretch, so a line with none - a single long word, or CJK -
 * is left alone rather than having its letters spread.
 */
function wordSpacing(
  pieces: readonly TextPiece[],
  availablePt: number,
  anchorWidthPt: number,
): number {
  let spaces = 0;
  for (const piece of pieces) {
    for (const char of piece.text) if (char === ' ') spaces += 1;
  }
  if (spaces === 0 || availablePt <= anchorWidthPt) return 0;
  return (availablePt - anchorWidthPt) / spaces;
}

/* -------------------------------------------------------------------------- */
/* setting                                                                    */
/* -------------------------------------------------------------------------- */

/** The directions whose lines stack from the left though the quarter turn sends the first right. */
export const STACKS_FROM_LEFT: ReadonlySet<VerticalText> = new Set([
  'mongolianVert',
  'wordArtVert',
]);

/** Where a paragraph's lines start in the column, and what is drawn in front of the first. */
interface Opening {
  readonly firstPt: number;
  readonly wrappedPt: number;
  readonly bullet: readonly TextPiece[];
}

/** T5's rule, over the bullet's own measured advance. A stacked frame draws no bullet. */
function openingOf(
  { bullet, marginLeft, indent }: ResolvedParagraph,
  { stackedGlyphs, verticalFace }: ReturnType<typeof frameAxes>,
  { measurer, cssFamilyFor }: LineTools,
): Opening {
  if (stackedGlyphs || bullet?.kind !== 'text') {
    return { firstPt: marginLeft + indent, wrappedPt: marginLeft, bullet: [] };
  }
  const font: RunFont = { family: bullet.typeface, sz: bullet.sz };
  const widthOf = (text: string): number => measurer.measure(text, font).width;
  const placed = bulletLayout(marginLeft, indent, widthOf(bullet.text));
  let leftPt = placed.bulletLeftPt - placed.firstLineLeftPt;
  const pieces = byScript(toCodePoints(bullet.text), verticalFace).map((points): TextPiece => {
    const text = points.join('');
    const piece = {
      source: bullet.text,
      text,
      font,
      cssFamily: cssFamilyFor(font),
      color: bullet.color,
      highlight: null,
      leftPt,
      widthPt: widthOf(text),
      risePt: 0,
      rules: [],
      upright: [],
    };
    leftPt += piece.widthPt;
    return piece;
  });
  return { firstPt: placed.firstLineLeftPt, wrappedPt: placed.wrappedLeftPt, bullet: pieces };
}

/** A line from its own top, and the height it has as the last of its block. */
interface LooseLine {
  readonly line: TextLine;
  readonly trimmedPt: number;
}

/** One paragraph's lines, broken at its own breaks and at the column's edge. */
function paragraphLines(
  paragraph: ResolvedParagraph,
  frame: ResolvedFrame,
  columnPt: number,
  tools: LineTools,
): readonly LooseLine[] {
  const { faceBox, measurer } = tools;
  const axes = frameAxes(frame.vertical);
  const { stackedGlyphs, verticalFace } = axes;
  const opening = openingOf(paragraph, axes, tools);
  const rightPt = columnPt - paragraph.marginRight;
  const wrapAt = (leftPt: number): number =>
    frame.wrap === 'none' ? UNWRAPPED_WIDTH_PT : Math.max(1, rightPt - leftPt);
  const out: LooseLine[] = [];

  paragraph.segments.forEach((segment, at) => {
    const cells = cellsOf(segment);
    const { text, measure } = rangeMeasurer(cells, measurer);
    const cellsPt = stackedGlyphs ? stackedCells(cells, faceBox) : [];
    const widthPt = wrapAt(opening.wrappedPt);
    const firstWidthPt = at === 0 ? wrapAt(opening.firstPt) : widthPt;
    const wrapped = stackedGlyphs
      ? stackedBoxes(cellsPt, firstWidthPt, widthPt)
      : wrapText({ text, widthPt, firstWidthPt, measure, hyphenWidthPt: measure(0, 0) });
    const boxes: readonly LineRange[] = wrapped.length === 0 ? [NOTHING] : wrapped;

    boxes.forEach((box, index) => {
      const closes = index === boxes.length - 1;
      const set = piecesOf(cells, box.start, box.end, measure, tools, verticalFace);
      const markFace = segment.mark.font.family;
      // A mark counts in its own face and shift, at the size the run before it asks for (T15).
      const markPt =
        ((cells.at(-1)?.run ?? segment.mark).font.sz / 100) *
        (segment.mark.baseline === 0 ? 1 : SHIFT_SIZE_RATIO);
      const sizePt = set.sizePt === 0 ? segment.mark.font.sz / 100 : set.sizePt;
      const lineCells = cellsPt.slice(box.start, box.end);
      // A stacked line's natural height is its widest cell, where any other's is 1.2 of its size.
      const emPt = stackedGlyphs
        ? (lineCells.length === 0
            ? wordArtCell(sizePt, faceBox.box(markFace))
            : Math.max(...lineCells)) / NATURAL_LINE_FACTOR
        : sizePt;
      const fonts = set.pieces.map(({ font }) => ({
        box: faceBox.box(font.family),
        sizePt: font.sz / 100,
      }));
      const split =
        stackedGlyphs || verticalFace
          ? CENTRED_SPLIT
          : sharedSplit(
              closes ? [...fonts, { box: faceBox.box(markFace), sizePt: markPt }] : fonts,
            );
      const heightPt = autofitAdvance(emPt, frame.lnSpcReduction, paragraph.lineSpacing);
      const dropPt = baselineDrop(heightPt, emPt, split);
      const across = (pieces: readonly TextPiece[]): readonly TextPiece[] =>
        verticalFace ? centredAcross(pieces, dropPt, tools) : pieces;
      const pieces = stackedGlyphs
        ? stoodInColumn(set.pieces, lineCells, dropPt, tools)
        : across(set.pieces);

      const first = out.length === 0;
      const startPt = first ? opening.firstPt : opening.wrappedPt;
      const availablePt = rightPt - startPt;
      // `measuredEnd` ends before the spaces a line breaks at (3.3), which no alignment counts.
      const anchorPt = stackedGlyphs
        ? lineCells.reduce((sum, cell) => sum + cell, 0)
        : measure(box.start, box.measuredEnd);
      const stretched = stretches(paragraph.align, closes && at === paragraph.segments.length - 1);
      out.push({
        line: {
          bullet: first ? across(opening.bullet) : [],
          topPt: 0,
          heightPt,
          baselinePt: dropPt,
          leftPt: startPt + (stretched ? 0 : alignOffset(paragraph.align, availablePt, anchorPt)),
          widthPt: stretched ? availablePt : stackedGlyphs ? anchorPt : set.widthPt,
          sizePt,
          wordSpacingPt: stretched ? wordSpacing(pieces, availablePt, anchorPt) : 0,
          pieces,
        },
        trimmedPt: lastLineHeight(heightPt, emPt, split),
      });
    });
  });
  return out;
}

/**
 * A body's lines, set in a column of a given width. Experiment T15, ADR 0067.
 *
 * The outer two paragraph spaces are dropped and the last line trimmed to its glyphs, unless
 * `@spcFirstLastPara` keeps all three. A paragraph's two spaces trade sides where lines stack
 * from the left.
 */
export function setText(
  { frame, paragraphs }: ResolvedText,
  columnPt: number,
  tools: LineTools,
): SetText {
  const kept = frame.spcFirstLastPara;
  const swapped = STACKS_FROM_LEFT.has(frame.vertical);
  const lines: TextLine[] = [];
  let atPt = 0;
  paragraphs.forEach((paragraph, index) => {
    const set = paragraphLines(paragraph, frame, columnPt, tools);
    const closes = index === paragraphs.length - 1;
    const beforePt =
      index > 0 || kept ? paragraphSpace(paragraph.spaceBefore, set[0]?.line.sizePt ?? 0) : 0;
    const afterPt =
      !closes || kept ? paragraphSpace(paragraph.spaceAfter, set.at(-1)?.line.sizePt ?? 0) : 0;
    atPt += swapped ? afterPt : beforePt;
    set.forEach(({ line, trimmedPt }, at) => {
      const heightPt = closes && at === set.length - 1 && !kept ? trimmedPt : line.heightPt;
      lines.push({ ...line, heightPt, topPt: atPt, baselinePt: atPt + line.baselinePt });
      atPt += heightPt;
    });
    atPt += swapped ? beforePt : afterPt;
  });
  return { lines, heightPt: atPt };
}
