/**
 * The committed oracle, as bytes.
 *
 * The reference is a file and files do not have versions that surprise you.
 * What is committed is the reduced grid rather than PowerPoint's PNG, for three
 * reasons: it is a quarter of the size, it needs no image decoder in CI, and a
 * PNG round-trips through a compressor whose output is not part of any
 * specification we can hold anyone to. ADR 0035.
 */

import { deflateSync, inflateSync } from 'node:zlib';

import { FidelityError } from '../errors.ts';

import type { Grid } from './reduce.ts';

/** `PXFG`, so a truncated or unrelated file fails at byte 0 rather than later. */
const MAGIC = 0x50584647;

const VERSION = 1;

/** Magic, version, cell, width, height. */
const HEADER_BYTES = 10;

export function chromaDims(width: number, height: number): { width: number; height: number } {
  return { width: Math.ceil(width / 2), height: Math.ceil(height / 2) };
}

export function encodeGrid(grid: Grid): Uint8Array {
  const chroma = chromaDims(grid.width, grid.height);
  const planes = grid.width * grid.height + 2 * chroma.width * chroma.height;
  const out = new Uint8Array(HEADER_BYTES + planes);
  const view = new DataView(out.buffer);
  view.setUint32(0, MAGIC, false);
  out[4] = VERSION;
  out[5] = grid.cell;
  view.setUint16(6, grid.width, true);
  view.setUint16(8, grid.height, true);

  let at = HEADER_BYTES;
  for (const value of grid.luma) out[at++] = value;
  for (const value of grid.cb) out[at++] = value;
  for (const value of grid.cr) out[at++] = value;
  return out;
}

/** `PXFS`: one deck's slides in one file, so the manifest has one entry per deck. */
const SET_MAGIC = 0x50584653;

/** Magic, version, count; the frames follow as one zlib stream (ADR 0067). */
const SET_VERSION = 2;
const SET_HEADER_BYTES = 6;

/** A set counts its slides in one byte. */
export const MAX_SET_SLIDES = 255;

/** The bytes one set may hold before it is packed, under the corpus's 512 KiB per-file cap. */
export const GRID_SET_BYTES = 480 * 1024;

/** The bytes one grid adds to a set: its frame, its name and its planes. */
export function gridSetBytes(key: string, grid: Grid): number {
  const chroma = chromaDims(grid.width, grid.height);
  return (
    5 +
    new TextEncoder().encode(key).length +
    HEADER_BYTES +
    grid.width * grid.height +
    2 * chroma.width * chroma.height
  );
}

/**
 * A deck's grids in as many sets as the budget needs, in slide order.
 *
 * A hundred 16:9 slides are 1.2 MiB, over the per-file cap; forty are not. Sharding by bytes
 * rather than by count keeps an A4 portrait deck, whose grids are two and a half times larger,
 * under the same cap.
 */
export function shardGridSets(
  grids: readonly { key: string; grid: Grid }[],
  budgetBytes = GRID_SET_BYTES,
): { key: string; grid: Grid }[][] {
  const shards: { key: string; grid: Grid }[][] = [];
  let current: { key: string; grid: Grid }[] = [];
  let bytes = SET_HEADER_BYTES;
  for (const entry of grids) {
    const size = gridSetBytes(entry.key, entry.grid);
    if (size + SET_HEADER_BYTES > budgetBytes) {
      throw new FidelityError(
        'FID_GRID_MALFORMED',
        `${entry.key} alone is ${String(size)} bytes, over the ${String(budgetBytes)} a set may hold`,
        entry.key,
      );
    }
    if (current.length > 0 && (bytes + size > budgetBytes || current.length === MAX_SET_SLIDES)) {
      shards.push(current);
      current = [];
      bytes = SET_HEADER_BYTES;
    }
    current.push(entry);
    bytes += size;
  }
  if (current.length > 0) shards.push(current);
  return shards;
}

/**
 * Every grid of one deck, keyed by slide.
 *
 * A file per slide would be 255 files and 255 manifest entries for what is one
 * measurement per deck; a single file for the whole corpus would be 3 MiB and
 * over the corpus's own per-file cap. Per deck is the grain the corpus is
 * already organised in.
 */
export function encodeGridSet(grids: readonly { key: string; grid: Grid }[]): Uint8Array {
  if (grids.length > MAX_SET_SLIDES) {
    throw new FidelityError(
      'FID_GRID_MALFORMED',
      `${String(grids.length)} slides in one set, and a set counts to ${String(MAX_SET_SLIDES)}`,
      String(grids.length),
    );
  }
  const parts: Uint8Array[] = [];
  for (const { key, grid } of grids) {
    const name = new TextEncoder().encode(key);
    if (name.length > 255) throw new FidelityError('FID_GRID_MALFORMED', `${key} is too long`, key);
    const body = encodeGrid(grid);
    const frame = new Uint8Array(5 + name.length);
    frame[0] = name.length;
    frame.set(name, 1);
    new DataView(frame.buffer).setUint32(1 + name.length, body.length, true);
    parts.push(frame, body);
  }

  const header = new Uint8Array(SET_HEADER_BYTES);
  new DataView(header.buffer).setUint32(0, SET_MAGIC, false);
  header[4] = SET_VERSION;
  header[5] = grids.length;
  return new Uint8Array(Buffer.concat([header, deflateSync(Buffer.concat(parts), { level: 9 })]));
}

/** The frames of a set, unpacked. */
function framesOf(packed: Uint8Array, subject: string): Uint8Array {
  try {
    return new Uint8Array(inflateSync(packed));
  } catch (cause) {
    throw new FidelityError(
      'FID_GRID_MALFORMED',
      `${subject} does not unpack: ${cause instanceof Error ? cause.message : String(cause)}`,
      subject,
    );
  }
}

export function decodeGridSet(bytes: Uint8Array, subject: string): ReadonlyMap<string, Grid> {
  const magic = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (bytes.length < SET_HEADER_BYTES || magic.getUint32(0, false) !== SET_MAGIC) {
    throw new FidelityError('FID_GRID_MALFORMED', `${subject} does not start with PXFS`, subject);
  }
  if (bytes[4] !== SET_VERSION) {
    throw new FidelityError(
      'FID_GRID_MALFORMED',
      `${subject} is not version ${String(SET_VERSION)}`,
      subject,
    );
  }
  const count = bytes[5] ?? 0;
  const frames = framesOf(bytes.subarray(SET_HEADER_BYTES), subject);
  const view = new DataView(frames.buffer);
  const out = new Map<string, Grid>();
  let at = 0;
  for (let i = 0; i < count; i++) {
    const nameLength = frames[at] ?? 0;
    if (at + 5 + nameLength > frames.length) {
      throw new FidelityError(
        'FID_GRID_MALFORMED',
        `${subject} holds ${String(i)} grids, not ${String(count)}`,
        subject,
      );
    }
    const key = new TextDecoder().decode(frames.subarray(at + 1, at + 1 + nameLength));
    const length = view.getUint32(at + 1 + nameLength, true);
    const from = at + 5 + nameLength;
    out.set(key, decodeGrid(frames.subarray(from, from + length), `${subject}:${key}`));
    at = from + length;
  }
  if (at !== frames.length) {
    throw new FidelityError(
      'FID_GRID_MALFORMED',
      `${subject} has ${String(frames.length - at)} trailing bytes`,
      subject,
    );
  }
  return out;
}

export function decodeGrid(bytes: Uint8Array, subject: string): Grid {
  if (bytes.length < HEADER_BYTES) {
    throw new FidelityError(
      'FID_GRID_MALFORMED',
      `${subject} is ${String(bytes.length)} bytes`,
      subject,
    );
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(0, false) !== MAGIC) {
    throw new FidelityError('FID_GRID_MALFORMED', `${subject} does not start with PXFG`, subject);
  }
  const version = bytes[4] ?? 0;
  if (version !== VERSION) {
    throw new FidelityError(
      'FID_GRID_MALFORMED',
      `${subject} is version ${String(version)}, not ${String(VERSION)}`,
      subject,
    );
  }
  const cell = bytes[5] ?? 0;
  const width = view.getUint16(6, true);
  const height = view.getUint16(8, true);
  const chroma = chromaDims(width, height);
  const lumaCount = width * height;
  const chromaCount = chroma.width * chroma.height;
  const expected = HEADER_BYTES + lumaCount + 2 * chromaCount;
  if (bytes.length !== expected) {
    throw new FidelityError(
      'FID_GRID_MALFORMED',
      `${subject} is ${String(bytes.length)} bytes, not the ${String(expected)} ` +
        `a ${String(width)}x${String(height)} grid needs`,
      subject,
    );
  }

  const at = HEADER_BYTES;
  return {
    width,
    height,
    cell,
    luma: [...bytes.subarray(at, at + lumaCount)],
    chromaWidth: chroma.width,
    chromaHeight: chroma.height,
    cb: [...bytes.subarray(at + lumaCount, at + lumaCount + chromaCount)],
    cr: [...bytes.subarray(at + lumaCount + chromaCount, expected)],
  };
}
