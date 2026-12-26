/**
 * Where PowerPoint's export puts a table's edges among the pixels of a device whose scale is named.
 *
 * It weighs a pixel by 8 samples across and 4 down, counted from the pixel's corner, and a browser by
 * area (C12, `corpus/ground-truth/table-pixels/`; ADR 0070). A sample stands for the cell right of and
 * below it, so a figure drawn round the cells of the samples it covers comes to the same share.
 */

import type { Vec } from '../transform.js';

/** A device's pixels under a table. */
export interface PixelGrid {
  /** One pixel in EMU, across and down: a named height can stretch the two apart. */
  readonly pixel: Vec;
  /** The table's top-left corner on the slide, which its own lengths are counted from. */
  readonly corner: Vec;
}

export type PixelAxis = keyof Vec;

/** How many samples of a pixel a line is weighed by, each way. */
const SAMPLES = { x: 8, y: 4 } as const;

/** Whole `parts` of a pixel. */
const inParts = (parts: number, round: (value: number) => number, at: number): number =>
  round(at * parts) / parts;

/**
 * A line's corner, in pixels: on the nearest 1/256, then on the sixteenth at or past it (C12,
 * `corner`).
 */
const kept = (at: number): number => inParts(16, Math.ceil, inParts(256, Math.round, at));

/** A length of the table's, placed among the pixels of the slide. */
function placed(
  grid: PixelGrid | null,
  axis: PixelAxis,
  at: number,
  place: (pixels: number) => number,
): number {
  if (grid === null) return at;
  const [pixel, corner] = [grid.pixel[axis], grid.corner[axis]];
  return place((corner + at) / pixel) * pixel - corner;
}

/**
 * Where the edge of a fill is drawn: kept on the nearest sixteenth, before the first pixel whose
 * centre is past it (C12, `fillEdge`, `fillCorner`).
 */
export const fillEdge = (grid: PixelGrid | null, axis: PixelAxis, at: number): number =>
  placed(grid, axis, at, (pixels) => Math.ceil(inParts(16, Math.round, pixels) - 0.5));

/** Where a level or upright edge of a line is drawn: before the first sample at or past it. */
export const lineEdge = (grid: PixelGrid | null, axis: PixelAxis, at: number): number =>
  placed(grid, axis, at, (pixels) => inParts(SAMPLES[axis], Math.ceil, kept(pixels)));

/** A length as far past itself as the middle of a cell is past its sample. */
export const sampleCell = (grid: PixelGrid | null, axis: PixelAxis, at: number): number =>
  placed(grid, axis, at, (pixels) => pixels + 0.5 / SAMPLES[axis]);

/** Where the corner of a slanted edge is drawn: that far past where it is kept. */
export const slantCorner = (grid: PixelGrid | null, axis: PixelAxis, at: number): number =>
  placed(grid, axis, at, (pixels) => kept(pixels) + 0.5 / SAMPLES[axis]);
