/**
 * Where a line starts in its column, and which of its gaps take the room it leaves. T8, T15.
 */

import type { TextAlign } from '@pptx-studio/model';

import { isWordGap, joinsBefore, type Char, type SetChars } from './pieces.js';

/** The alignments that stretch a line to the full column width. */
const JUSTIFYING: ReadonlySet<TextAlign> = new Set(['just', 'justLow', 'dist', 'thaiDist']);

/** Whether this alignment stretches this line to the full column. */
export function stretches(align: TextAlign, lastLine: boolean): boolean {
  return align === 'dist' || (JUSTIFYING.has(align) && !lastLine);
}

/** Where a line starts in its room, which is before it where the line is the wider. */
export function alignOffset(align: TextAlign, roomPt: number, widthPt: number): number {
  if (align === 'ctr') return (roomPt - widthPt) / 2;
  if (align === 'r') return roomPt - widthPt;
  return 0;
}

/** Whether a character can be parted from its neighbours: not in shaped text, nor past the BMP. */
const isLoose = ({ char, style }: Char): boolean =>
  !style.shaped && (char.codePointAt(0) ?? 0) <= 0xffff;

/**
 * Whether an alignment widens the gap between two characters: words in every one, and letters
 * under `dist`, in Japanese, Chinese and Korean under `just`, and in Thai under `thaiDist`.
 */
function widens(align: TextAlign, one: Char, next: Char): boolean {
  if (isWordGap(one)) return align !== 'justLow' || !one.style.shaped;
  if (joinsBefore(next)) return false;
  if (align === 'thaiDist') return one.style.thai;
  if (align !== 'dist' && align !== 'just') return false;
  const asked = align === 'dist' || one.style.spreads || next.style.spreads;
  return asked && isLoose(one) && isLoose(next);
}

/** A line as it was broken. */
export interface BrokenLine {
  readonly chars: readonly Char[];
  /** How many of them come before the spaces it closes with. */
  readonly seen: number;
  /** Whether the last of those is a mark that hangs past the line's room. */
  readonly hangs: boolean;
}

/** What a line is set in. */
export interface LineRoom {
  readonly align: TextAlign;
  /** From where the line would start to the right margin. */
  readonly roomPt: number;
  /** Whether it was wrapped to that; under `wrap="none"` it was not, and is never stretched. */
  readonly wrapped: boolean;
  /** Whether a break or the end of the paragraph closes it, and whether the latter does. */
  readonly closes: boolean;
  readonly last: boolean;
}

export interface AlignedLine extends SetChars {
  /** How far into its room it starts. */
  readonly offsetPt: number;
  /** What an alignment counts of it: all but its closing spaces, which count unwrapped. */
  readonly widthPt: number;
}

/**
 * A line set in its room, given how wide a stretch of characters is.
 *
 * One that would stretch with nothing to widen is centred where its row ends, and left where it
 * wraps. No wrapped line starts before its room, even one with a mark that hangs (T15).
 */
export function setInRoom(
  { chars, seen, hangs }: BrokenLine,
  { align, roomPt, wrapped, closes, last }: LineRoom,
  widthOf: (chars: readonly Char[]) => number,
): AlignedLine {
  const stretched = wrapped && stretches(align, last);
  /** How many gaps before each character are widened, and in the end how many are. */
  const before = [0];
  chars.forEach((one, index) => {
    const next = chars[index + 1];
    const takes = stretched && index < seen - 1 && next !== undefined && widens(align, one, next);
    before.push((before[index] ?? 0) + (takes ? 1 : 0));
  });
  const gaps = before.at(-1) ?? 0;
  const naturalPt = widthOf(chars.slice(0, wrapped ? seen : chars.length));
  const sparePt = roomPt - (hangs ? widthOf(chars.slice(0, seen - 1)) : naturalPt);
  const sharePt = gaps > 0 && sparePt > 0 ? sparePt / gaps : 0;

  const alone = stretched && gaps === 0 && closes;
  const movedPt = alignOffset(alone ? 'ctr' : align, roomPt, naturalPt);
  return {
    chars,
    seen,
    sharePt,
    widened: (index) => (before[index + 1] ?? gaps) > (before[index] ?? gaps),
    startOf: (index) => widthOf(chars.slice(0, index)) + sharePt * (before[index] ?? gaps),
    offsetPt: wrapped ? Math.max(0, movedPt) : movedPt,
    widthPt: naturalPt + sharePt * gaps,
  };
}
