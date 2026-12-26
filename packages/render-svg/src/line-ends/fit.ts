/**
 * What is drawn of a line between its two ends: cut short for its heads, lengthened for a square
 * cap, and begun where PowerPoint begins it (C13, `corpus/ground-truth/line-ends/`; ADR 0071).
 */

import { pathData, type PathSegment, type Point } from '@pptx-studio/geometry';
import { dashArray, type LineHead, type ResolvedLine } from '@pptx-studio/paint';

import type { Vec } from '../transform.js';

import { bandAlong, type BandPen } from './band.js';
import { apartFromEnds, dashesAlong, goingOn, type Past } from './dashes.js';
import { growthOf, sweptAlong } from './pixels.js';
import type { InPixels } from './round.js';
import {
  apart,
  chordsAlong,
  closedData,
  dataOf,
  endOf,
  headingOf,
  leave,
  lengthOf,
  reversed,
  SAME,
  stretchesOf,
  trackAlong,
  trackData,
  tracksOf,
  wayTo,
  type Step,
  type Track,
} from './track.js';

/** A head where it is drawn: its point, and the way back from it along the line. */
export interface PlacedHead {
  readonly head: LineHead;
  readonly at: Point;
  readonly back: Point;
}

/** The heads a line's start and its end are drawn with. */
export interface Ends {
  readonly head: LineHead | null;
  readonly tail: LineHead | null;
}

export const NO_ENDS: Ends = { head: null, tail: null };

export interface FittedLine {
  /** `null` where the heads have taken all of it. */
  readonly left: Track | null;
  readonly heads: readonly PlacedHead[];
  /** How much further its start and its end would be out of sight under their heads. */
  readonly hidden: readonly [start: number, end: number];
}

const NOTHING_HIDDEN = [0, 0] as const;

/* -------------------------------------------------------------------------- */
/* heads                                                                      */
/* -------------------------------------------------------------------------- */

/**
 * One head on the start of a line. It points away from where the line is first out of its reach.
 */
function fitStart(track: Track, head: LineHead): FittedLine {
  const out = leave(track, head.reach);
  const gone = { left: null, hidden: NOTHING_HIDDEN };
  // An arrow stroked with a pen of no width points the way the line sets out.
  const back = head.reach === 0 ? headingOf(track) : wayTo(track.start, out?.at ?? endOf(track));
  // A line that ends where it starts points nowhere.
  if (back === null) return { ...gone, heads: [] };
  const heads = [{ head, at: track.start, back }];
  if (out === null) return { ...gone, heads };
  const { x, y } = track.start;
  const start = { x: x + back.x * head.cut, y: y + back.y * head.cut };
  const [next] = out.rest;
  // From the cut the line goes straight to its next corner, or to where a curve comes out.
  const onto: readonly Step[] =
    next?.kind === 'line' || head.cut >= head.reach ? [] : [{ kind: 'line', to: out.at }];
  // Only what goes straight on from the head is out of sight under it.
  const aside = next === undefined ? 0 : back.x * (next.to.y - y) - back.y * (next.to.x - x);
  const straight = next?.kind === 'line' && Math.abs(aside) <= SAME;
  return {
    left: { start, steps: [...onto, ...out.rest], closed: false },
    heads,
    hidden: [straight ? head.hidden : 0, 0],
  };
}

/**
 * Both heads of an open line: the first is fitted to the line, and the second to what that leaves.
 */
export function fitHeads(track: Track, { head, tail }: Ends): FittedLine {
  const first =
    head === null ? { left: track, heads: [], hidden: NOTHING_HIDDEN } : fitStart(track, head);
  if (tail === null) return first;
  const last = fitStart(reversed(first.left ?? track), tail);
  return {
    left: first.left === null || last.left === null ? null : reversed(last.left),
    heads: [...first.heads, ...last.heads],
    hidden: [first.hidden[0], last.hidden[0]],
  };
}

/* -------------------------------------------------------------------------- */
/* caps and dashes                                                            */
/* -------------------------------------------------------------------------- */

/** A line's last `by` before its start, as a line of its own that ends there. */
function runUp(track: Track, by: number): Track | null {
  const heading = by === 0 ? null : headingOf(track);
  if (heading === null) return null;
  const { x, y } = track.start;
  const start = { x: x - heading.x * by, y: y - heading.y * by };
  return { start, steps: [{ kind: 'line', to: track.start }], closed: false };
}

/**
 * A line drawn on past its start and past its end: one stroke, so that its ends and corners are
 * painted as one with it.
 */
function prolonged(track: Track, { before, after }: Past): Track {
  const start = runUp(track, before);
  const end = runUp(reversed(track), after);
  const steps: Step[] = [...track.steps];
  if (start !== null && steps[0]?.kind !== 'line') steps.unshift(...start.steps);
  if (end !== null && steps.at(-1)?.kind === 'line') steps.pop();
  if (end !== null) steps.push({ kind: 'line', to: end.start });
  return { start: start?.start ?? track.start, steps, closed: false };
}

/** A closed run opened where its dashes begin: at the start of its last edge that goes anywhere. */
function opened({ start, steps }: Track): Track {
  const last = steps.at(-1);
  const home: Step = { kind: 'line', to: start };
  const end = last?.to ?? start;
  if (apart(end, start) > SAME) return { start: end, steps: [home, ...steps], closed: false };
  // A curve that comes back begins within a chord of its start, as PowerPoint flattens it.
  if (last?.kind !== 'line' || steps.length < 2) return { start, steps, closed: false };
  const rest = steps.slice(0, -1);
  return { start: rest.at(-1)?.to ?? start, steps: [home, ...rest], closed: false };
}

/* -------------------------------------------------------------------------- */
/* a path                                                                     */
/* -------------------------------------------------------------------------- */

/** What a line is drawn with. */
export interface Pen {
  readonly line: ResolvedLine;
  /**
   * What it is stroked with, and its heads, dashes and square caps are counted in: twice an inset
   * line's own.
   */
  readonly width: number;
  /** Whether only the half of it to the right of the line is painted. */
  readonly inset: boolean;
  /** How much larger each way an inset pen draws an outline without a hollow. */
  readonly grows: Vec;
  /** A pixel, for a pen that draws what one sweeps on its corner with no heads or dashes. */
  readonly thin: Vec | null;
  /** What a line is cut into chords by, where it is not drawn as the curves it has. */
  readonly inPixels: InPixels;
}

export interface Stroke {
  /** SVG path data. */
  readonly d: string;
  /** How far into the pen's dashes it begins, or `null` for one drawn whole. */
  readonly phase: number | null;
}

export interface DrawnLine {
  /** None where the heads have taken all of it, or it is drawn as an outline. */
  readonly strokes: readonly Stroke[];
  /** The outline an inset pen fills, as SVG path data. */
  readonly band: string;
  /** The outlines of what a pixel sweeps, as SVG path data. */
  readonly swept: string;
  readonly heads: readonly PlacedHead[];
  /** Whether where its strokes begin and end depends on how wide the pen is. */
  readonly byPen: boolean;
}

/**
 * What a pen draws of a path with these heads on every run of it, or `null` where that is the path
 * as it is written. A square cap is drawn in, so the pen's own has to be flat.
 */
export function drawnLine(
  segments: readonly PathSegment[],
  { line, width, inset, grows, thin, inPixels }: Pen,
  ends: Ends,
): DrawnLine | null {
  const { cap, join } = line;
  const dashes = line.dash === null ? null : dashArray(line.dash, width, cap);
  const headed = ends.head !== null || ends.tail !== null;
  const tracks = tracksOf(segments);
  if (!headed && !inset && dashes === null) {
    const outlines =
      thin === null
        ? []
        : tracks.flatMap((track) => sweptAlong(chordsAlong(track, inPixels), thin));
    // A line that comes to one pixel has only its caps.
    if (outlines.length === 0) return null;
    const swept = outlines.map(closedData).join('');
    return { strokes: [], band: '', swept, heads: [], byPen: true };
  }

  const strokes = new Map<number | null, string>();
  const heads: PlacedHead[] = [];
  let band = '';
  let byPen = headed;
  const stroke = (d: string, phase: number | null): void => {
    strokes.set(phase, (strokes.get(phase) ?? '') + d);
  };
  const fill = (corners: readonly Point[], closed = false): void => {
    const pen: BandPen = { width: width / 2, cap: cap === 'rnd' ? 'round' : 'flat', join };
    band += pathData(bandAlong(corners, closed, pen));
  };

  const drawClosed = (track: Track, alone: boolean): void => {
    // A round-capped dash is a pen into an outline, where its own line begins (C13, `round`).
    const lead = cap === 'rnd' ? width : 0;
    if (!inset) {
      if (dashes === null) stroke(trackData(track), null);
      else stroke(trackData(opened(track)), -lead);
      return;
    }
    const larger = alone ? growthOf(chordsAlong(track, inPixels), grows) : undefined;
    const outline = chordsAlong(track, inPixels, larger);
    if (dashes === null) {
      fill(outline, true);
      return;
    }
    const round = chordsAlong(opened(trackAlong(outline, true)), inPixels);
    const drawn = stretchesOf(round, dashesAlong(lengthOf(round), dashes, lead));
    for (const dash of drawn) fill(dash);
  };

  const drawOpen = (track: Track): void => {
    // An inset pen's heads are fitted to its line's chords, as its dashes are (C13, `chords`).
    const along = inset ? trackAlong(chordsAlong(track, inPixels), false) : track;
    const { left, heads: placed, hidden } = fitHeads(along, ends);
    heads.push(...placed);
    if (left === null) return;
    // A square cap is half a pen more of an end with no head, and a round one is there under a head
    // too.
    const square = cap === 'sq' ? width / 2 : 0;
    const [start, end] = cap === 'rnd' ? NOTHING_HIDDEN : hidden;
    const past: Past = {
      before: ends.head === null ? square : start,
      after: ends.tail === null ? square : end,
      within: ends.tail === null ? square : 0,
    };
    const unchanged = past.before === 0 && past.after === 0;
    byPen ||= !unchanged;
    if (!inset && (dashes === null || unchanged)) {
      const drawn = unchanged ? left : prolonged(left, past);
      stroke(trackData(drawn), dashes === null ? null : 0);
      return;
    }
    const corners = chordsAlong(left, inPixels);
    const length = lengthOf(corners);
    const drawn = goingOn(dashesAlong(length, dashes ?? []), length, past);
    if (inset) {
      for (const dash of stretchesOf(corners, drawn)) fill(dash);
      return;
    }
    // The browser dashes what lies between the first dash and the last, whose caps are none of its
    // own.
    const { ends: capped, between } = apartFromEnds(drawn);
    for (const dash of stretchesOf(corners, capped)) stroke(dataOf(dash), null);
    if (between === null) return;
    for (const rest of stretchesOf(corners, [between])) stroke(dataOf(rest), between.from);
  };

  for (const track of tracks) {
    if (track.closed) drawClosed(track, tracks.length === 1);
    else drawOpen(track);
  }
  const stretches = [...strokes].map(([phase, d]) => ({ d, phase }));
  return { strokes: stretches, band, swept: '', heads, byPen };
}
