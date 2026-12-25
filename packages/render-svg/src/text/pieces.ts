/**
 * A line's characters as they are drawn: in which font, how wide, and in which pieces.
 *
 * Nothing here knows how wide a column is. `align.ts` shares a line's room out, `lines.ts` breaks.
 */

import {
  SOFT_HYPHEN,
  centredDrop,
  cssFamily,
  holdsMarks,
  isThai,
  kerningEnabled,
  scriptSlotOf,
  spreadsCharacters,
  stackedPen,
  toCodePoints,
  uprightPen,
  wordArtCell,
  type FaceBox,
  type FaceBoxProbe,
  type FaceRules,
  type RunFont,
  type TextMeasurer,
} from '@pptx-studio/text';
import type { Rgba } from '@pptx-studio/paint';

import type { ResolvedRun } from './resolve.js';

/** One stretch of characters drawn in one font, as one element. */
export interface TextPiece {
  /** The characters to draw: after `@cap`, without soft hyphens, with the hyphen of a wrap at one. */
  readonly text: string;
  readonly font: RunFont;
  /** The CSS `font-family` value, computed once so two emitters cannot differ. */
  readonly cssFamily: string;
  readonly color: Rgba | null;
  /** Points from the line's own left edge, which is not always where the piece before ends. */
  readonly leftPt: number;
  /** How far drawing it moves the pen, with both spacings. */
  readonly widthPt: number;
  /** Its baseline above the line's, a subscript's below it. Upright glyphs have a place each. */
  readonly risePt: number;
  /** Added after every character: `@spc`, and its share of a stretched line. */
  readonly letterSpacingPt: number;
  /** Added after every space besides, where a stretched line parts only its words. */
  readonly wordSpacingPt: number;
  /** Whether its pairs are kerned, which `@kern` allows from a size up (T2). */
  readonly kerned: boolean;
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

/** What setting a line asks for: widths, face boxes, and how a face is ruled and named. */
export interface LineTools {
  readonly measurer: TextMeasurer;
  readonly faceBox: FaceBoxProbe;
  /** The rules for a typeface, so a caller decides what an unmeasured one gets. */
  readonly rulesFor: (typeface: string) => FaceRules;
  /** The CSS `font-family` a piece is drawn in. */
  readonly cssFamilyFor: (font: RunFont) => string;
}

/** How glyphs sit across their line: along it, sideways beside upright kanji, or stacked down it. */
export type Stance = 'level' | 'turned' | 'stacked';

/** The run's own family, quoted: what a renderer that draws where it measured says. */
export function askedFamily(font: RunFont): string {
  return cssFamily(font.family);
}

/** A superscript or subscript is drawn at two thirds of the size it asked for. */
export const SHIFT_SIZE_RATIO = 2 / 3;

/** `cap="small"` draws the uppercased lowercase at four fifths of the size. */
export const SMALL_CAPS_RATIO = 0.8;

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

/** A run in one font it is drawn in: its only one, unless `cap="small"` gives it two. */
export interface Style {
  readonly run: ResolvedRun;
  /** The font after `@cap` and `@baseline`, which never both shrink it (T15). */
  readonly font: RunFont;
  readonly sizePt: number;
  readonly box: FaceBox;
  /** Whether its language holds a mark to its line, and lets `just` part its characters. */
  readonly holdsMarks: boolean;
  readonly spreads: boolean;
  /** Whether the run has a character drawn joined to others, which keeps all of them together. */
  readonly shaped: boolean;
  /** Whether `thaiDist` parts its letters. */
  readonly thai: boolean;
}

/** One character of a line. */
export interface Char {
  readonly char: string;
  readonly style: Style;
}

/** How far a run's baseline is raised above its line's, by the size it asks for (T8). */
export const riseOf = ({ baseline, font }: ResolvedRun): number =>
  ((baseline / 100000) * font.sz) / 100;

export const isShifted = ({ baseline }: ResolvedRun): boolean => baseline !== 0;

const slotOf = (char: string): ReturnType<typeof scriptSlotOf> =>
  scriptSlotOf(char.codePointAt(0) ?? 0);

/** The characters of a row's runs, each with how it is drawn. */
export function charsOf(
  runs: readonly ResolvedRun[],
  { faceBox }: Pick<LineTools, 'faceBox'>,
): readonly Char[] {
  return runs.flatMap((run) => {
    const traits = {
      holdsMarks: holdsMarks(run),
      spreads: spreadsCharacters(run),
      shaped: /\p{M}/u.test(run.text) || toCodePoints(run.text).some((c) => slotOf(c) === 'cs'),
      thai: isThai(run) && /\p{Script=Thai}/u.test(run.text),
    };
    return capStretches(run.text, run.caps).flatMap(({ text, sizeRatio }) => {
      const font = {
        ...run.font,
        sz: run.font.sz * (isShifted(run) ? SHIFT_SIZE_RATIO : sizeRatio),
      };
      const style: Style = {
        run,
        font,
        sizePt: font.sz / 100,
        box: faceBox.box(font.family),
        ...traits,
      };
      return toCodePoints(text).map((char) => ({ char, style }));
    });
  });
}

/** A list cut wherever two neighbours are told apart. */
export function cutWhere<T>(
  items: readonly T[],
  parts: (before: T, after: T) => boolean,
): readonly (readonly [T, ...T[]])[] {
  const out: [T, ...T[]][] = [];
  let before: T | undefined;
  for (const item of items) {
    const open = out.at(-1);
    if (open === undefined || parts(before as T, item)) out.push([item]);
    else open.push(item);
    before = item;
  }
  return out;
}

const textOf = (chars: readonly Char[]): string =>
  chars
    .map(({ char }) => char)
    .filter((char) => char !== SOFT_HYPHEN)
    .join('');

/**
 * How far characters move the pen, or how many cells' worth they stack.
 *
 * Two runs are measured apart, so the one kern pair PowerPoint keeps across them is lost (T8).
 */
export function advanceOf(
  chars: readonly Char[],
  stance: Stance,
  { measurer }: Pick<LineTools, 'measurer'>,
): number {
  let widthPt = 0;
  for (const alike of cutWhere(chars, (a, b) => a.style !== b.style)) {
    const [{ style }] = alike;
    const text = textOf(alike);
    widthPt +=
      stance === 'stacked'
        ? toCodePoints(text).length * cellOf(style)
        : measurer.measure(text, style.font).width;
  }
  return widthPt;
}

/** The square cell one character of a stacked column takes (ADR 0040), at the size drawn (T15). */
export const cellOf = ({ sizePt, box }: Pick<Style, 'sizePt' | 'box'>): number =>
  wordArtCell(sizePt, box);

/** How wide a glyph is drawn, which the cell of a stacked one is not. */
export const glyphWidthOf = (
  { char, style }: { readonly char: string; readonly style: Pick<Style, 'font'> },
  { measurer }: Pick<LineTools, 'measurer'>,
): number => measurer.measure(char, style.font).width;

/** A line's characters once its room is shared out, soft hyphens gone. */
export interface SetChars {
  readonly chars: readonly Char[];
  /** How many of them come before the spaces the line closes with. */
  readonly seen: number;
  /** What each gap that takes a share of the line's room adds, or 0 where the line has its width. */
  readonly sharePt: number;
  /** Whether the gap after the character at an index takes one. */
  readonly widened: (index: number) => boolean;
  /** Where the character at an index starts from the line's left edge, or where the last one ends. */
  readonly startOf: (index: number) => number;
}

export const isSpace = ({ char }: Char): boolean => char === ' ';
/** What CSS word spacing widens, and every justified line: a space and a no-break one (T15). */
export const isWordGap = ({ char }: Char): boolean => char === ' ' || char === '\u00a0';

/**
 * Whether a browser draws a character in one cluster with the one before, which no letter spacing
 * parts: a mark, Thai sara am, and the vowels and finals of a decomposed Hangul syllable.
 */
export const joinsBefore = ({ char }: Char): boolean => /^[\p{M}\u0e33\u1160-\u11ff]$/u.test(char);

/** Whether a glyph of a turned line stands upright: all that `a:ea` draws (T11). */
const standsUpright = ({ char }: Char): boolean => slotOf(char) === 'ea';

/** The characters of one piece, and whether the gaps between them are the widened ones. */
interface Cut {
  readonly from: number;
  readonly to: number;
  readonly spread: boolean;
}

/**
 * Where one element must end and the next begin: at a new font, at an upright glyph beside a
 * sideways one, and in a stretched line where the parted characters begin or end.
 */
function cutsOf({ chars, seen, sharePt, widened }: SetChars, stance: Stance): readonly Cut[] {
  /** Whether the gap after a character is a widened one, or null where a piece may have either. */
  const spreadAfter = (index: number): boolean | null => {
    const [one, next] = [chars[index] as Char, chars[index + 1]];
    if (next === undefined || next.style !== one.style || index === seen - 1) return null;
    return isWordGap(one) || joinsBefore(next) ? null : widened(index);
  };
  const out: { from: number; to: number; spread: boolean | null }[] = [];
  chars.forEach((one, index) => {
    const open = out.at(-1);
    const before = chars[index - 1];
    const spread = spreadAfter(index);
    const opens =
      open === undefined ||
      before?.style !== one.style ||
      (stance === 'turned' && standsUpright(before) !== standsUpright(one)) ||
      (sharePt > 0 && index === seen) ||
      (spread !== null && open.spread !== null && spread !== open.spread);
    if (opens) out.push({ from: index, to: index + 1, spread });
    else out[out.length - 1] = { ...open, to: index + 1, spread: open.spread ?? spread };
  });
  return out.map((cut) => ({ ...cut, spread: cut.spread === true }));
}

/**
 * The pieces of one line, from its own left edge.
 *
 * `centrePt` is the middle of a turned or stacked line from its leading edge, which every glyph on
 * it is centred on before its run raises it (T11, T15).
 */
export function piecesOf(
  line: SetChars,
  stance: Stance,
  centrePt: number,
  tools: LineTools,
): readonly TextPiece[] {
  const { chars, seen, sharePt, widened, startOf } = line;
  return cutsOf(line, stance).map(({ from, to, spread }): TextPiece => {
    const own = chars.slice(from, to);
    const { style } = own[0] as Char;
    const { run, font } = style;
    const risePt = riseOf(run);
    const sunkPt = stance === 'turned' ? centredDrop(style.sizePt, style.box) : 0;
    const letterPt = spread ? sharePt : 0;
    const parted = own.filter((one, i) => isWordGap(one) && from + i < seen && widened(from + i));
    const wordPt = spread || parted.length === 0 ? 0 : sharePt;
    const alone = stance === 'stacked' || (stance === 'turned' && standsUpright(own[0] as Char));
    const upright = alone
      ? own.map((one, i): UprightGlyph => {
          const { alongPt, acrossPt } = penOf(one, stance, centrePt - risePt, tools);
          return { text: one.char, alongPt: startOf(from + i) + alongPt, acrossPt };
        })
      : [];
    return {
      text: textOf(own),
      font,
      cssFamily: tools.cssFamilyFor(font),
      color: run.color,
      leftPt: startOf(from),
      widthPt:
        advanceOf(own, stance, tools) +
        letterPt * own.filter((one) => !joinsBefore(one)).length +
        wordPt * own.filter(isWordGap).length,
      risePt: alone ? 0 : risePt - sunkPt,
      letterSpacingPt: alone ? 0 : (font.spc ?? 0) / 100 + letterPt,
      wordSpacingPt: alone ? 0 : wordPt,
      kerned: kerningEnabled(font.kern, font.sz),
      upright,
    };
  });
}

/** Where a glyph placed alone is drawn from, in the cell it has along the line. */
export function penOf(
  one: Char,
  stance: Stance,
  centrePt: number,
  tools: Pick<LineTools, 'measurer'>,
): ReturnType<typeof uprightPen> {
  const { style } = one;
  const { sizePt, box } = style;
  const advancePt = glyphWidthOf(one, tools);
  return stance === 'stacked'
    ? stackedPen({ sizePt, advancePt, cellPt: cellOf(style), centrePt, descent: box.descent })
    : uprightPen({ sizePt, advancePt, centrePt, ideographic: box.ideographic });
}
