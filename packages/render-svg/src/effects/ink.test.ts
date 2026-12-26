/** The rectangle nodes paint in, against the pixels the browser paints of them. */

import { MIN_PX_PER_PT, type Box } from '@pptx-studio/paint';
import { describe, expect, it } from 'vitest';

import { element, serializeSvg, type SvgElement } from '../node.js';
import type { Attrs } from '../paint.js';
import { rasterOf } from '../testing/raster.js';
import { EMU_PER_POINT } from '../transform.js';
import { inkOf } from './ink.js';

/** A picture's side in pixels, one of which is a point and `UNIT` of what nodes are written in. */
const [SIDE, UNIT] = [240, 100];

/** The rectangle of the pixels a node paints, in pixels; what is a 255th inked is painted. */
async function seen(node: SvgElement): Promise<readonly number[]> {
  const svg = serializeSvg(
    element(
      'svg',
      {
        xmlns: 'http://www.w3.org/2000/svg',
        width: SIDE,
        height: SIDE,
        viewBox: `0 0 ${String(SIDE * UNIT)} ${String(SIDE * UNIT)}`,
      },
      [node],
    ),
  );
  const picture = await rasterOf(svg, SIDE, SIDE);
  let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
  for (let y = 0; y < SIDE; y++) {
    for (let x = 0; x < SIDE; x++) {
      if (picture.ink(x, y) === 0) continue;
      [left, top] = [Math.min(left, x), Math.min(top, y)];
      [right, bottom] = [Math.max(right, x + 1), Math.max(bottom, y + 1)];
    }
  }
  return [left, top, right, bottom];
}

const edges = (box: Box | null): readonly number[] => {
  if (box === null) return [Infinity, Infinity, -Infinity, -Infinity];
  const { x, y, w, h } = box;
  return [x, y, x + w, y + h].map((edge) => edge / UNIT);
};

/** How far each edge of the ink is past the pixels painted: under nothing where it cuts some. */
async function past(node: SvgElement): Promise<readonly number[]> {
  const [mine, painted] = [edges(inkOf([node])), await seen(node)];
  return mine.map((edge, i) => (edge - (painted[i] ?? NaN)) * (i < 2 ? -1 : 1));
}

const PEN = { fill: 'none', stroke: '#000000', 'stroke-width': 9 * UNIT };
const at = (...numbers: number[]): string => numbers.map((v) => v * UNIT).join(' ');

/** Numbers from 0 to 1 that are the same in every run (Park and Miller's generator). */
function numbersFrom(seed: number): () => number {
  let state = seed;
  return () => (state = (state * 16807) % 2147483647) / 2147483647;
}

const next = numbersFrom(7);
const pick = <T>(...from: readonly T[]): T => from[Math.floor(next() * from.length)] as T;
const point = (): string => at(70 + next() * 100, 70 + next() * 100);
/** A node for each of so many, and how far its rectangle is past its pixels on every side. */
const pastEach = (count: number, node: (i: number) => SvgElement) =>
  Promise.all(
    Array.from({ length: count }, (_, i) => node(i)).map(
      async (one) => [JSON.stringify(one.attrs), await past(one)] as const,
    ),
  );
const pen = (): Attrs => ({
  ...PEN,
  'stroke-width': pick(4, 9, 15) * UNIT,
  'stroke-linejoin': pick('miter', 'round', 'bevel'),
  'stroke-linecap': pick('butt', 'round', 'square'),
  'stroke-miterlimit': pick(1.2, 2, 4),
});

describe('the rectangle of what is painted', () => {
  it('is that of its pixels for any straight line, whatever its corners and ends', async () => {
    const off = await pastEach(120, (i) => {
      const points = Array.from({ length: 2 + (i % 4) }, point);
      return element('path', { d: `M${points.join('L')}${pick('', 'Z')}`, ...pen() });
    });
    // An edge is somewhere in the last pixel it inks, and a sharp corner may leave its last blank.
    expect(off.filter(([, sides]) => sides.some((by) => by < -1 || by > 1))).toEqual([]);
  });

  it('holds every curve, and no more than the points it is drawn towards', async () => {
    const off = await pastEach(90, (i) => {
      const curve = [
        () => `Q${point()} ${point()}`,
        () => `C${point()} ${point()} ${point()}`,
        () => {
          const [rx, ry, turn] = [30 + next() * 40, 30 + next() * 40, Math.round(next() * 180)];
          return `A${at(rx, ry)} ${String(turn)} ${pick('0', '1')} ${pick('0', '1')} ${point()}`;
        },
      ][i % 3];
      return element('path', { d: `M${point()}${curve?.() ?? ''}`, ...pen() });
    });
    expect(off.filter(([, sides]) => sides.some((by) => by < -1))).toEqual([]);
  });

  it('holds all round a curve that is shorter than its pen is wide', async () => {
    const wide = { ...PEN, 'stroke-width': 40 * UNIT, 'stroke-linejoin': 'bevel' };
    for (const curve of [
      `Q${at(105, 95, 110, 100)}`,
      `C${at(102, 94, 108, 94, 110, 100)}`,
      `A${at(5, 5)} 0 0 1 ${at(110, 100)}`,
    ]) {
      const sides = await past(element('path', { d: `M${at(100, 100)}${curve}`, ...wide }));
      expect(Math.min(...sides), curve).toBeGreaterThanOrEqual(-1);
    }
  });

  it('is that of its pixels for an ellipse, on its axes or in the halves of a turned head', async () => {
    const quarters = [
      [120, 90],
      [180, 120],
      [120, 150],
      [60, 120],
    ].map((to) => `A${at(60, 30)} 0 0 1 ${at(...to)}`);
    const round = element('path', { d: `M${at(60, 120)}${quarters.join('')}Z`, ...PEN });
    expect(Math.max(...(await past(round)).map(Math.abs))).toBeLessThanOrEqual(1);
    // Its corners are up to an eighth of it further out than it is.
    const [cos, sin] = [Math.cos(0.5) * 50, Math.sin(0.5) * 50];
    const [from, to] = [at(120 - cos, 120 - sin), at(120 + cos, 120 + sin)];
    const half = (end: string): string =>
      `A${at(50, 20)} ${String((0.5 * 180) / Math.PI)} 0 1 ${end}`;
    const oval = element('path', { d: `M${from}${half(to)}${half(from)}Z`, fill: '#000000' });
    const sides = await past(oval);
    expect(Math.min(...sides)).toBeGreaterThan(-1);
    expect(Math.max(...sides)).toBeLessThan(50 / 8);
  });

  it('is the same for an ellipse as for one with its radii the other way and turned by a quarter', () => {
    const half = (radii: string): SvgElement =>
      element('path', { d: `M${at(120, 20)}A${radii} 0 1 ${at(120, 220)}`, ...PEN });
    const [turned, upright] = [`${at(100, 10)} 90`, `${at(10, 100)} 0`].map((radii) =>
      edges(inkOf([half(radii)])),
    );
    turned?.forEach((edge, i) => {
      expect(edge).toBeCloseTo(upright?.[i] ?? NaN, 6);
    });
  });

  it('counts what follows a closed run from where that began', async () => {
    const d = `M${at(200, 40)}L${at(200, 60)}L${at(180, 60)}ZL${at(40, 40)}`;
    const sides = await past(element('path', { d, ...PEN, 'stroke-linejoin': 'round' }));
    expect(Math.max(...sides.map(Math.abs))).toBeLessThanOrEqual(1);
  });

  it('has a pointed corner where a closed run began, though it went back there itself', async () => {
    const corners = [at(120, 40), at(160, 160), at(80, 160)];
    for (const back of ['', `L${at(120, 40)}`]) {
      const sides = await past(element('path', { d: `M${corners.join('L')}${back}Z`, ...PEN }));
      expect(Math.max(...sides.map(Math.abs)), back).toBeLessThanOrEqual(1);
    }
  });

  it('ends at the points of its corners', () => {
    const corners = [at(50, 50), at(90, 50), at(90, 90), at(50, 90)];
    const square = element('path', { d: `M${corners.join('L')}Z`, ...PEN });
    expect(edges(inkOf([square]))).toEqual([45.5, 45.5, 94.5, 94.5]);
  });

  it('has no point of a corner sharper than a limit nobody wrote', async () => {
    // Its two sides would meet 4.56 halves of the pen from it, and SVG's limit is 4.
    const d = `M${at(93, 160)}L${at(120, 40)}L${at(147, 160)}`;
    const sides = await past(element('path', { d, ...PEN }));
    expect(Math.max(...sides.map(Math.abs))).toBeLessThanOrEqual(1);
  });

  it.each(['butt', 'round', 'square'])(
    'is that of its pixels for a point with %s ends',
    async (cap) => {
      const pen = { ...PEN, 'stroke-width': 10 * UNIT, 'stroke-linecap': cap };
      for (const on of [`L${at(120, 120)}`, 'Z']) {
        const node = element('path', { d: `M${at(120, 120)}${on}`, ...pen });
        expect(edges(inkOf([node])), on).toEqual(await seen(node));
      }
    },
  );

  it('is of every node, with one that is moved where it is moved to', async () => {
    const box = element('rect', {
      x: 50 * UNIT,
      y: 60 * UNIT,
      width: 40 * UNIT,
      height: 20 * UNIT,
      fill: '#000000',
    });
    const line = element('path', {
      d: `M${at(100, 100)}L${at(150, 100)}`,
      ...PEN,
      transform: `translate(${at(20, 30)})`,
    });
    expect(edges(inkOf([box]))).toEqual([50, 60, 90, 80]);
    expect(edges(inkOf([line]))).toEqual([120, 125.5, 170, 134.5]);
    const both = element('g', { opacity: 0.5 }, [box, line]);
    expect(edges(inkOf([both]))).toEqual([50, 60, 170, 134.5]);
    expect(Math.max(...(await past(both)).map(Math.abs))).toBeLessThanOrEqual(1);
  });

  it('is none of what has no paint', () => {
    const d = `M${at(50, 50)}L${at(90, 90)}`;
    expect(inkOf([])).toBeNull();
    expect(inkOf([element('path', { d, fill: 'none', stroke: 'none' })])).toBeNull();
    expect(inkOf([element('path', { d, fill: 'none' }), element('path', { d: '' })])).toBeNull();
    const box = { x: 0, y: 0, width: UNIT, height: UNIT };
    expect(inkOf([element('rect', { ...box, fill: 'none' })])).toBeNull();
    expect(edges(inkOf([element('path', { d, stroke: 'none' })]))).toEqual([50, 50, 90, 90]);
  });

  it('is as high as a line, however thin that is', () => {
    const d = `M${at(50, 50)}L${at(90, 50)}`;
    expect(inkOf([element('path', { d, ...PEN, 'stroke-width': 2 })])?.h).toBe(2);
    // One that names no width is one unit wide, as SVG has it.
    expect(inkOf([element('path', { d, fill: 'none', stroke: '#000000' })])?.h).toBe(1);
  });

  it('takes a line that no transform scales to be as wide as at the least scale there is', () => {
    const hair = { ...PEN, 'stroke-width': 1, 'vector-effect': 'non-scaling-stroke' };
    const ink = inkOf([element('path', { d: `M${at(50, 50)}L${at(90, 50)}`, ...hair })]);
    expect(ink?.h).toBe(EMU_PER_POINT / MIN_PX_PER_PT);
  });
});
