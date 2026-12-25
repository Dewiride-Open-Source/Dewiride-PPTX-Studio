/**
 * Where a line may end, and where it does.
 *
 * Experiment T3, 2212 readings of 2212 where UAX #14 fits 1878, so there is no Unicode line-break
 * table here (ADR 0029). What depends on a run's language is T15's (ADR 0067).
 */

import { TextError } from '../errors.js';
import { BUILT_IN_KINSOKU, HANGING_PUNCTUATION, type KinsokuSets } from './kinsoku.js';

/** The `a:pPr` attributes that tailor line breaking; an absent one is neither `true` nor `false`. */
export interface BreakTailoring {
  /**
   * `@latinLnBrk`, which opens every position. Absent is `false` in PowerPoint, though ECMA-376
   * says `true` (T3).
   */
  readonly latinLnBrk?: boolean | undefined;
  /** `@eaLnBrk`, which changes nothing: absent, `1` and `0` lay out alike at every width (T3). */
  readonly eaLnBrk?: boolean | undefined;
  /** `@hangingPunct`: whether one of `HANGING_PUNCTUATION` may hang. Absent is `true` (T3). */
  readonly hangingPunct?: boolean | undefined;
}

export interface BreakOptions {
  readonly tailoring?: BreakTailoring | undefined;
  /** The kinsoku sets in force, from `kinsokuInForce`; PowerPoint's own where absent. */
  readonly kinsoku?: KinsokuSets | undefined;
  /**
   * Whether the code point at an index is in a run whose marks are held to their line, which
   * `holdsMarks` says. None is where absent, as in text that names no language (T15).
   */
  readonly holdsMarksAt?: ((index: number) => boolean) | undefined;
}

const SPACE = ' ';

/** What a line may end after besides a space: hyphen-minus, en dash, em dash, soft hyphen (T3). */
const BREAK_AFTER: ReadonlySet<string> = new Set(['-', '\u2013', '\u2014', '\u00ad']);

/** What closes the positions on both sides of itself, `@latinLnBrk` or not (T3). */
const GLUE: ReadonlySet<string> = new Set(['\u2011', '\u00a0']);

/** Invisible until a line wraps at it, and then it draws a hyphen. */
export const SOFT_HYPHEN = '\u00ad';

/** Han, kana and Hangul; punctuation and the width forms are `Script=Common`, and named by range. */
const EA_SCRIPT = /^[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]$/u;

/** CJK Symbols and Punctuation: the ideographic comma and stop, the brackets. */
const CJK_PUNCT_START = 0x3000;
const CJK_PUNCT_END = 0x303f;
/** Halfwidth and Fullwidth Forms: the fullwidth ASCII and the halfwidth kana. */
const WIDTH_FORMS_START = 0xff00;
const WIDTH_FORMS_END = 0xffef;

export function isEastAsian(ch: string): boolean {
  const cp = ch.codePointAt(0);
  if (cp === undefined) return false;
  if (cp >= CJK_PUNCT_START && cp <= CJK_PUNCT_END) return true;
  if (cp >= WIDTH_FORMS_START && cp <= WIDTH_FORMS_END) return true;
  return EA_SCRIPT.test(ch);
}

/** Code points, not UTF-16 units. Every index in this module counts these. */
export function toCodePoints(text: string): readonly string[] {
  return [...text];
}

/**
 * Every position at which a line may end, ascending: `k` ends one after code point `k - 1`.
 *
 * The end of the text is not among them, since it is not a choice.
 */
export function breakOpportunities(text: string, options: BreakOptions = {}): readonly number[] {
  return opportunitiesOf(toCodePoints(text), options);
}

/** One past the last code point of `[from, to)` that is not one of the spaces it closes with. */
function visibleEndOf(points: readonly string[], from: number, to: number): number {
  let end = to;
  while (end > from && points[end - 1] === SPACE) end -= 1;
  return end;
}

function opportunitiesOf(points: readonly string[], options: BreakOptions): readonly number[] {
  const latinLnBrk = options.tailoring?.latinLnBrk ?? false;
  const { noStart, noEnd } = options.kinsoku ?? BUILT_IN_KINSOKU;
  const holdsAt = options.holdsMarksAt ?? ((): boolean => false);
  const out: number[] = [];

  for (let k = 1; k < points.length; k += 1) {
    const before = points[k - 1];
    const after = points[k];
    if (before === undefined || after === undefined || after === SPACE) continue;
    if (GLUE.has(before) || GLUE.has(after)) continue;

    // A mark is held through the spaces between it and the break (T15).
    const last = visibleEndOf(points, 0, k) - 1;
    const end = points[last] ?? before;
    const eastAsian = isEastAsian(end) || isEastAsian(after);
    if (before !== SPACE && !BREAK_AFTER.has(before) && !eastAsian && !latinLnBrk) continue;
    // Marks beside Latin alone are never held, whatever sets a file states (T3).
    if (eastAsian && ((noStart.has(after) && holdsAt(k)) || (noEnd.has(end) && holdsAt(last)))) {
      continue;
    }

    out.push(k);
  }
  return out;
}

/** The width in points of the code points in `[start, end)`. */
export type RangeMeasurer = (start: number, end: number) => number;

export interface WrapInput extends BreakOptions {
  readonly text: string;
  /** The usable width, in points: the frame width less `lIns` and `rIns`. */
  readonly widthPt: number;
  /** The first line's width, where an indent or a bullet makes it another. */
  readonly firstWidthPt?: number | undefined;
  readonly measure: RangeMeasurer;
  /**
   * The advance, in points, of the hyphen drawn for the soft one at an index, in that run's face.
   *
   * A line that wraps there is charged for it (T3).
   */
  readonly measureHyphen: (index: number) => number;
}

export interface LineBox {
  /** Index of the first code point on the line. */
  readonly start: number;
  /** One past the last code point on the line, the spaces it closes with included. */
  readonly end: number;
  /** One past the last code point before those spaces, which is as far as an alignment counts. */
  readonly visibleEnd: number;
  /** Whether the last of them is a mark hung past the edge, which no justified line makes room for. */
  readonly hangs: boolean;
  /** Whether the line wraps at a soft hyphen, and so draws a hyphen in its place. */
  readonly hyphen: boolean;
  /** Every code point on the line. */
  readonly text: string;
}

/**
 * The largest `k` in `(from, n]` whose width fits, at least one code point past `from`.
 *
 * Scanned, because prefix widths are not monotone in a shaped script: an Arabic letter can join the
 * one before it into a shorter form. Past twice the width no such dip recovers (T3).
 */
function widestFit(measure: RangeMeasurer, from: number, n: number, widthPt: number): number {
  let best = from + 1;
  for (let k = from + 1; k <= n; k += 1) {
    const width = measure(from, k);
    if (width <= widthPt) best = k;
    else if (width > widthPt * 2) break;
  }
  return best;
}

function checkWidth(value: number, what: string, positive: boolean): number {
  if (!Number.isFinite(value) || value < 0 || (positive && value === 0)) {
    throw new TextError(
      'TEXT_BREAK_WIDTH',
      `${what} ${String(value)} is not a width`,
      String(value),
    );
  }
  return value;
}

/**
 * Break `text` into lines, each the longest that ends where one may and fits (T3).
 *
 * Neither the spaces a line closes with nor one hanging mark before them is charged to its width.
 */
export function wrapText(input: WrapInput): readonly LineBox[] {
  const { measure, measureHyphen, holdsMarksAt, tailoring } = input;
  const restWidthPt = checkWidth(input.widthPt, 'wrap width', true);
  const firstWidthPt = checkWidth(input.firstWidthPt ?? restWidthPt, 'wrap width', true);
  const points = toCodePoints(input.text);
  const n = points.length;
  const opportunities = opportunitiesOf(points, input);

  const mayHang = (index: number): boolean =>
    (tailoring?.hangingPunct ?? true) &&
    HANGING_PUNCTUATION.has(points[index] ?? '') &&
    holdsMarksAt?.(index) === true;
  const wrapsAtHyphen = (k: number): boolean => k < n && points[k - 1] === SOFT_HYPHEN;
  /** What ending a line at `k` costs. */
  const charged = (from: number, k: number): number => {
    const end = visibleEndOf(points, from, k);
    const width = measure(from, end > from && mayHang(end - 1) ? end - 1 : end);
    return wrapsAtHyphen(k)
      ? width + checkWidth(measureHyphen(k - 1), 'hyphen width', false)
      : width;
  };

  const lines: LineBox[] = [];
  let from = 0;
  while (from < n) {
    const widthPt = lines.length === 0 ? firstWidthPt : restWidthPt;
    let end = from;
    for (const k of opportunities) {
      if (k <= from) continue;
      if (charged(from, k) <= widthPt) end = k;
      // The cost only rises from here, but for the hyphen a soft one adds to its own position.
      else if (!wrapsAtHyphen(k)) break;
    }
    if (charged(from, n) <= widthPt) end = n;
    if (end === from) {
      // Nothing fits, so the word is cut where it does, and still takes the spaces after it (T3).
      end = widestFit(measure, from, n, widthPt);
      while (end < n && points[end] === SPACE) end += 1;
    }

    const visibleEnd = visibleEndOf(points, from, end);
    lines.push({
      start: from,
      end,
      visibleEnd,
      hangs: visibleEnd > from && mayHang(visibleEnd - 1) && measure(from, visibleEnd) > widthPt,
      hyphen: wrapsAtHyphen(end),
      text: points.slice(from, end).join(''),
    });
    from = end;
  }
  return lines;
}
