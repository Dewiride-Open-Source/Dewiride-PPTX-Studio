/**
 * Where the dashes of a line lie along it, and what a square cap adds to them (C13, `square`; ADR
 * 0071).
 */

import { SAME, type Stretch } from './track.js';

/** More dashes than this are a solid line, as more than a million are to Skia (`SkDashPath`). */
const MOST = 50_000;

/** Each dash of a line `length` long, the first of them `lead` from its start. */
export function dashesAlong(
  length: number,
  dashes: readonly number[],
  lead = 0,
): readonly Stretch[] {
  const period = dashes.reduce((a, b) => a + b, 0);
  const count = ((length / period) * dashes.length) / 2;
  // A line with no dashes is one.
  if (period === 0 || count > MOST) return [{ from: 0, to: length, before: 0, after: 0 }];
  const out: Stretch[] = [];
  for (let k = 0, from = lead; from < length; from += dashes[k++ % dashes.length] ?? NaN) {
    const to = Math.min(from + (dashes[k % dashes.length] ?? NaN), length);
    if (k % 2 === 0) out.push({ from, to, before: 0, after: 0 });
  }
  return out;
}

/** How far a line goes on past its two ends. */
export interface Past {
  readonly before: number;
  readonly after: number;
  /** The most there can be of the line after its last dash for that one to go on. */
  readonly within: number;
}

/** Dashes as the first and the last of them, and as the stretch the others lie along. */
export function apartFromEnds(dashes: readonly Stretch[]): {
  readonly ends: readonly Stretch[];
  readonly between: Stretch | null;
} {
  const [second, lastButOne] = [dashes[1], dashes.at(-2)];
  if (dashes.length < 3 || second === undefined || lastButOne === undefined) {
    return { ends: dashes, between: null };
  }
  const ends = [...dashes.slice(0, 1), ...dashes.slice(-1)];
  return { ends, between: { ...second, to: lastButOne.to } };
}

/**
 * The dashes of a line `length` long, the first and the last of which go on past their own ends.
 */
export function goingOn(
  dashes: readonly Stretch[],
  length: number,
  { before, after, within }: Past,
): readonly Stretch[] {
  return dashes.map((dash, i) => ({
    ...dash,
    before: i === 0 ? before : 0,
    after: i === dashes.length - 1 && length - dash.to <= within + SAME ? after : 0,
  }));
}
