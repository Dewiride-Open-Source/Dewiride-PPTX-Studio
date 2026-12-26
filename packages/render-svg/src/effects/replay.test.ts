/** Every drawing C16 had PowerPoint put under effects, painted again from its markup. */

import { describe, expect, it } from 'vitest';

import measured from '../../../../corpus/ground-truth/effects.json' with { type: 'json' };
import { renderSlide } from '../slide.js';
import { tallyOf } from '../testing/findings.js';
import { rasterOf } from '../testing/raster.js';
import { slideOf } from '../testing/sheet.js';

interface Probe {
  readonly id: string;
  readonly drawing: string;
  readonly asks: string | null;
  readonly under: readonly string[];
  /** Whether its fills are red. */
  readonly isRed?: true;
  readonly isWider?: true;
  /** Whether the red of it alone is looked at. */
  readonly isRedAlone: boolean;
  readonly xml: string;
  /** The edges of the rectangle it paints, in points from the drawing's corner, or none. */
  readonly painted: readonly number[] | null;
  /** The colors at the spots of its question. */
  readonly colors?: readonly string[];
}

const PROBES = measured.probes as readonly Probe[];
const SPOTS: Readonly<Record<string, readonly number[]>> = measured.spots;
const SLIDE = { cx: 12192000, cy: 6858000 };
/** Pixels to the point, how far from white one is read as painted, and a drawing's corner in points. */
const [SCALE, SEEN, CORNER] = [2, 8, [60, 50]] as const;
/** The middle of a drawing whose colors are read, in points down. */
const MIDDLE = CORNER[1] + 30;

/** An image of the deck's by its relationship: a black one, or one whose left half is red. */
function media(rel: string): { bytes: Uint8Array; contentType: string } {
  const canvas = document.createElement('canvas');
  [canvas.width, canvas.height] = [80, 60];
  const context = canvas.getContext('2d');
  if (context === null) throw new Error('no 2d context');
  context.fillRect(0, 0, 80, 60);
  context.fillStyle = '#FF0000';
  if (rel === 'rId3') context.fillRect(0, 0, 40, 60);
  const [, encoded = ''] = canvas.toDataURL('image/png').split(',');
  const bytes = Uint8Array.from(atob(encoded), (char) => char.charCodeAt(0));
  return { bytes, contentType: 'image/png' };
}

interface Painted {
  readonly box: readonly number[] | null;
  readonly colors: readonly (readonly number[])[];
}

async function painted({ xml, asks, isRedAlone }: Probe): Promise<Painted> {
  const [width, height] = [960 * SCALE, 540 * SCALE];
  const svg = renderSlide(slideOf(xml), SLIDE, { idPrefix: 'e', width, media });
  const picture = await rasterOf(svg, width, height, [0, 0, width, height]);
  let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
  for (let y = 0; y < 180 * SCALE; y++) {
    for (let x = 0; x < 320 * SCALE; x++) {
      const [red, green] = picture.rgb(x, y);
      if ((isRedAlone ? red : 255) - green <= SEEN) continue;
      [left, top] = [Math.min(left, x), Math.min(top, y)];
      [right, bottom] = [Math.max(right, x + 1), Math.max(bottom, y + 1)];
    }
  }
  const edges = [left, top, right, bottom].map((edge, i) => edge / SCALE - (CORNER[i % 2] ?? NaN));
  const spots = SPOTS[asks ?? ''] ?? [];
  const colors = spots.map((at) => picture.rgb((CORNER[0] + at) * SCALE, MIDDLE * SCALE));
  return { box: left > right ? null : edges, colors };
}
const channels = (color: string): readonly number[] =>
  [0, 2, 4].map((at) => parseInt(color.slice(at, at + 2), 16));

const probeOf = (drawing: string, ...under: readonly string[]): Probe => {
  const probe = PROBES.find(
    (one) => one.drawing === drawing && one.under.join() === under.join() && !one.isRed,
  );
  if (probe === undefined) throw new Error(`no probe of ${drawing} under ${under.join()}`);
  return probe;
};
const edges = (box: readonly number[] | null): readonly number[] => {
  if (box === null) throw new Error('nothing is painted');
  return box;
};
/** The most any edge or channel is from another's. */
const apart = (one: readonly number[], other: readonly number[]): number =>
  Math.max(...one.map((edge, i) => Math.abs(edge - (other[i] ?? NaN))));

const lying = PROBES.filter(({ colors, isWider }) => colors === undefined && isWider !== true);
const PIXEL = 1 / SCALE;
/**
 * The questions of an edge that a blur moves where it is not upright, or after another blur. Chromium blurs
 * with three boxes on a processor, which are a sixteenth narrower than the Gaussian they stand for.
 */
const MOVED: readonly (string | null)[] = ['round', 'lit'];

describe('an effect', () => {
  it.each(lying.filter((probe) => probe.painted !== null))(
    'is seen where PowerPoint has it in $id',
    async (probe) => {
      const { box } = await painted(probe);
      const near = MOVED.includes(probe.asks) ? 3 * PIXEL : PIXEL;
      expect(apart(edges(box), edges(probe.painted))).toBeLessThanOrEqual(near);
    },
  );

  it.each(lying.filter((probe) => probe.painted === null))(
    'is not seen in $id, as in PowerPoint',
    async (probe) => {
      expect((await painted(probe)).box).toBeNull();
    },
  );

  // Chromium blurs with three boxes, which is up to three shades from a Gaussian.
  it.each(PROBES.filter(({ colors }) => colors !== undefined))(
    'is as strong as PowerPoint has it in $id',
    async (probe) => {
      const isSoft = probe.under.some((name) => name === 'mist' || name === 'haze');
      const { colors } = await painted(probe);
      const theirs = (probe.colors ?? []).map(channels);
      const off = colors.map((color, i) => apart(color, theirs[i] ?? []));
      expect(Math.max(...off), colors.join(' | ')).toBeLessThanOrEqual(isSoft ? 3 : 1);
    },
  );

  it.each(PROBES.filter(({ isWider }) => isWider === true))(
    'is cut to all that is painted in $id, where PowerPoint leaves more',
    async (probe) => {
      const plain = await painted(probeOf(probe.drawing));
      const mine = edges((await painted(probe)).box);
      expect(apart(mine, edges(plain.box))).toBeLessThanOrEqual(PIXEL);
      expect(apart(mine, edges(probe.painted))).toBeGreaterThan(2);
    },
  );

  it('is told from every rival reading of it', () => {
    expect(tallyOf(measured.findings)).toEqual({ questions: 13, rivals: 22, open: [] });
  });
});
