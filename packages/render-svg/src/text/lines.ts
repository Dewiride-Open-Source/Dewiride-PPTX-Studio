/**
 * A body's paragraphs as lines: broken, spaced, set in their column and given a baseline.
 *
 * Nothing here knows where the block goes; `layout.ts` turns and anchors it. ADR 0067.
 */

import {
  autofitAdvance,
  baselineDrop,
  bulletLayout,
  CENTRED_SPLIT,
  frameAxes,
  lastLineHeight,
  NATURAL_LINE_FACTOR,
  paragraphSpace,
  sharedSplit,
  SOFT_HYPHEN,
  wrapText,
  type LineBox,
  type VerticalText,
} from '@pptx-studio/text';

import { setInRoom, type BrokenLine } from './align.js';
import { highlightsOf, rulesOf, type TextHighlight, type TextRule } from './decoration.js';
import {
  advanceOf,
  cellOf,
  charsOf,
  isShifted,
  isSpace,
  piecesOf,
  SHIFT_SIZE_RATIO,
  type Char,
  type LineTools,
  type SetChars,
  type Stance,
  type Style,
  type TextPiece,
} from './pieces.js';
import type {
  ResolvedFrame,
  ResolvedParagraph,
  ResolvedRun,
  ResolvedSegment,
  ResolvedText,
} from './resolve.js';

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
  /** To the end of its last character, not of the spaces it closes with, unless it is unwrapped. */
  readonly widthPt: number;
  readonly pieces: readonly TextPiece[];
  /** What is painted behind the pieces, and what over them. */
  readonly highlights: readonly TextHighlight[];
  readonly rules: readonly TextRule[];
}

/** A body's lines in the order read, from the top of their own block and the left of its column. */
export interface SetText {
  readonly lines: readonly TextLine[];
  /** The block's height across its lines, which an anchor moves. */
  readonly heightPt: number;
  /** The block's near and far edge along its lines, their paragraphs' margins with them (T15). */
  readonly edgesPt: readonly [from: number, to: number];
}

/** The width under `wrap="none"`: past any line, since `wrapText` refuses an infinite one. */
const UNWRAPPED_WIDTH_PT = 1e6;

/** The directions whose lines stack from the left though the quarter turn sends the first right. */
export const STACKS_FROM_LEFT: ReadonlySet<VerticalText> = new Set([
  'mongolianVert',
  'wordArtVert',
]);

function stanceOf(vertical: VerticalText): Stance {
  const { stackedGlyphs, verticalFace } = frameAxes(vertical);
  return stackedGlyphs ? 'stacked' : verticalFace ? 'turned' : 'level';
}

/** Where a paragraph's lines start in the column, and what is drawn in front of the first. */
interface Opening {
  readonly firstPt: number;
  readonly wrappedPt: number;
  /** The bullet's characters, from the first line's left edge. */
  readonly bullet: SetChars | null;
}

/** T5's rule, over the bullet's own measured advance. A stacked frame draws no bullet. */
function openingOf(
  { bullet, marginLeft, indent }: ResolvedParagraph,
  stance: Stance,
  tools: LineTools,
): Opening {
  if (stance === 'stacked' || bullet?.kind !== 'text') {
    return { firstPt: marginLeft + indent, wrappedPt: marginLeft, bullet: null };
  }
  const run: ResolvedRun = {
    text: bullet.text,
    font: { family: bullet.typeface, sz: bullet.sz },
    color: bullet.color,
    highlight: null,
    underline: undefined,
    strike: undefined,
    caps: undefined,
    baseline: 0,
    lang: undefined,
    altLang: undefined,
  };
  const chars = charsOf([run], tools);
  const widthOf = (count: number): number => advanceOf(chars.slice(0, count), stance, tools);
  const placed = bulletLayout(marginLeft, indent, widthOf(chars.length));
  return {
    firstPt: placed.firstLineLeftPt,
    wrappedPt: placed.wrappedLeftPt,
    bullet: {
      chars,
      seen: chars.length,
      sharePt: 0,
      widened: () => false,
      startOf: (index) => placed.bulletLeftPt - placed.firstLineLeftPt + widthOf(index),
    },
  };
}

/** A row's characters broken into lines no wider than their room, one where it has none. */
function brokenLines(
  { runs }: ResolvedSegment,
  { tailoring }: ResolvedParagraph,
  [firstWidthPt, widthPt]: readonly [first: number, rest: number],
  stance: Stance,
  tools: LineTools,
): readonly BrokenLine[] {
  const chars = charsOf(runs, tools);
  const hyphenAt = (index: number): readonly Char[] => {
    const one = chars[index];
    return one === undefined ? [] : [{ ...one, char: '-' }];
  };
  const boxes: readonly LineBox[] = wrapText({
    text: chars.map(({ char }) => char).join(''),
    widthPt,
    firstWidthPt,
    measure: (from, to) => advanceOf(chars.slice(from, to), stance, tools),
    measureHyphen: (index) => advanceOf(hyphenAt(index), stance, tools),
    holdsMarksAt: (index) => chars[index]?.style.holdsMarks === true,
    tailoring,
  });
  if (boxes.length === 0) return [{ chars: [], seen: 0, hangs: false }];
  return boxes.map(({ start, end, hangs, hyphen }) => {
    const drawn = [
      ...chars.slice(start, end).filter(({ char }) => char !== SOFT_HYPHEN),
      ...(hyphen ? hyphenAt(end - 1) : []),
    ];
    const seen = drawn.findLastIndex((one) => !isSpace(one)) + 1;
    return { chars: drawn, seen, hangs };
  });
}

/** What a line's height and baseline follow: a face, at the size it counts at. */
type Sized = Pick<Style, 'box' | 'sizePt'>;

/**
 * The mark that closes a row, which counts in its own face and shift, at the size the run before it
 * asks for, or alone at its own (T15).
 */
function markOf({ runs, mark }: ResolvedSegment, { faceBox }: Pick<LineTools, 'faceBox'>): Sized {
  const { font } = runs.at(-1) ?? mark;
  return {
    box: faceBox.box(mark.font.family),
    sizePt: (font.sz / 100) * (isShifted(mark) ? SHIFT_SIZE_RATIO : 1),
  };
}

/** A line from its own top, and what the lines around it need to know of it. */
interface LooseLine {
  readonly line: TextLine;
  /** The size whose natural line this is, which a percentage of space before or after it is of. */
  readonly emPt: number;
  /** Its height as the last of its block. */
  readonly trimmedPt: number;
  /** Where it would start if nothing aligned it, and where its paragraph ends. */
  readonly startPt: number;
  readonly marginRight: number;
}

/** One paragraph's lines, broken at its own breaks and at the column's edge. */
function paragraphLines(
  paragraph: ResolvedParagraph,
  frame: ResolvedFrame,
  columnPt: number,
  tools: LineTools,
): readonly LooseLine[] {
  const stance = stanceOf(frame.vertical);
  const opening = openingOf(paragraph, stance, tools);
  const wrapped = frame.wrap !== 'none';
  const rightPt = columnPt - paragraph.marginRight;
  const roomFrom = (leftPt: number): number =>
    wrapped ? Math.max(1, rightPt - leftPt) : UNWRAPPED_WIDTH_PT;
  const restPt = roomFrom(opening.wrappedPt);
  const out: LooseLine[] = [];

  paragraph.segments.forEach((segment, at) => {
    const widths = [at === 0 ? roomFrom(opening.firstPt) : restPt, restPt] as const;
    const broken = brokenLines(segment, paragraph, widths, stance, tools);
    broken.forEach((row, index) => {
      const closes = index === broken.length - 1;
      const first = out.length === 0;
      const startPt = first ? opening.firstPt : opening.wrappedPt;
      const set = setInRoom(
        row,
        {
          align: paragraph.align,
          roomPt: rightPt - startPt,
          wrapped,
          closes,
          last: closes && at === paragraph.segments.length - 1,
        },
        (chars) => advanceOf(chars, stance, tools),
      );

      const sizes: readonly Sized[] = [
        ...new Set(row.chars.map(({ style }) => style)),
        ...(closes ? [markOf(segment, tools)] : []),
      ];
      // A stacked line's natural height is its widest cell, where any other's is 1.2 of its size.
      const columnCellPt = stance === 'stacked' ? Math.max(...sizes.map(cellOf)) : 0;
      const emPt =
        stance === 'stacked'
          ? columnCellPt / NATURAL_LINE_FACTOR
          : Math.max(...sizes.map(({ sizePt }) => sizePt));
      const split = stance === 'level' ? sharedSplit(sizes) : CENTRED_SPLIT;
      const heightPt = autofitAdvance(emPt, frame.lnSpcReduction, paragraph.lineSpacing);
      const dropPt = baselineDrop(heightPt, emPt, split);
      out.push({
        line: {
          bullet:
            first && opening.bullet !== null ? piecesOf(opening.bullet, stance, dropPt, tools) : [],
          topPt: 0,
          heightPt,
          baselinePt: dropPt,
          leftPt: startPt + set.offsetPt,
          widthPt: set.widthPt,
          pieces: piecesOf(set, stance, dropPt, tools),
          highlights: highlightsOf(set, stance, { sizes, closes, columnPt: columnCellPt }),
          rules: rulesOf(set, stance, tools),
        },
        emPt,
        trimmedPt: lastLineHeight(heightPt, emPt, split),
        startPt,
        marginRight: paragraph.marginRight,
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
  let fromPt = Infinity;
  let toPt = -Infinity;
  paragraphs.forEach((paragraph, index) => {
    const set = paragraphLines(paragraph, frame, columnPt, tools);
    const closes = index === paragraphs.length - 1;
    const beforePt =
      index > 0 || kept ? paragraphSpace(paragraph.spaceBefore, set[0]?.emPt ?? 0) : 0;
    const afterPt =
      !closes || kept ? paragraphSpace(paragraph.spaceAfter, set.at(-1)?.emPt ?? 0) : 0;
    atPt += swapped ? afterPt : beforePt;
    set.forEach(({ line, trimmedPt, startPt, marginRight }, at) => {
      const heightPt = closes && at === set.length - 1 && !kept ? trimmedPt : line.heightPt;
      lines.push({ ...line, heightPt, topPt: atPt, baselinePt: atPt + line.baselinePt });
      atPt += heightPt;
      fromPt = Math.min(fromPt, line.leftPt - startPt);
      toPt = Math.max(toPt, line.leftPt + line.widthPt + marginRight);
    });
    atPt += swapped ? beforePt : afterPt;
  });
  return { lines, heightPt: atPt, edgesPt: lines.length === 0 ? [0, 0] : [fromPt, toPt] };
}
