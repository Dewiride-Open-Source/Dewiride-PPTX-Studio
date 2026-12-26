/**
 * Every table C12 had PowerPoint draw, drawn again from its markup: pixel for pixel as PowerPoint
 * weighs one, and in a browser, which weighs it by area; ADR 0070.
 */

import { describe, expect, it } from 'vitest';

import brush from '../../../../corpus/ground-truth/table-pixels/brush.json' with { type: 'json' };
import corner from '../../../../corpus/ground-truth/table-pixels/corner.json' with { type: 'json' };
import ends from '../../../../corpus/ground-truth/table-pixels/ends.json' with { type: 'json' };
import fillCorner from '../../../../corpus/ground-truth/table-pixels/fill-corner.json' with { type: 'json' };
import fillEdge from '../../../../corpus/ground-truth/table-pixels/fill-edge.json' with { type: 'json' };
import heads from '../../../../corpus/ground-truth/table-pixels/heads.json' with { type: 'json' };
import inset from '../../../../corpus/ground-truth/table-pixels/inset.json' with { type: 'json' };
import kinds from '../../../../corpus/ground-truth/table-pixels/kinds.json' with { type: 'json' };
import least from '../../../../corpus/ground-truth/table-pixels/least.json' with { type: 'json' };
import pattern from '../../../../corpus/ground-truth/table-pixels/pattern.json' with { type: 'json' };
import pen from '../../../../corpus/ground-truth/table-pixels/pen.json' with { type: 'json' };
import place from '../../../../corpus/ground-truth/table-pixels/place.json' with { type: 'json' };
import slant from '../../../../corpus/ground-truth/table-pixels/slant.json' with { type: 'json' };
import { renderSlide, slideNode } from '../slide.js';
import { numbers } from '../testing/figures.js';
import { tallyOf, type Finding } from '../testing/findings.js';
import {
  apartOf,
  furthest,
  greysOf,
  rasterOf,
  type PixelBox,
  type Raster,
} from '../testing/raster.js';
import { HALF_CELL, layersOf, sampled, wholeLines } from '../testing/samples.js';
import { slideOf } from '../testing/sheet.js';
import { EMU_PER_POINT } from '../transform.js';

/* -------------------------------------------------------------------------- */
/* the fixture                                                                */
/* -------------------------------------------------------------------------- */

interface Scans {
  readonly width: number;
  /** Across each edge: where it lies in pixels, the first pixel read, and a grey for each. */
  readonly across: readonly (readonly number[])[];
  readonly down: readonly (readonly number[])[];
}

interface Square {
  readonly left: number;
  readonly top: number;
  readonly side: number;
  /** Row by row in hex, a run of one grey as the grey, a star and how many. */
  readonly greys: string;
}

interface Squares {
  readonly width: number;
  readonly patches: readonly Square[];
}

interface Probe {
  readonly id: string;
  readonly xml: string;
  readonly scans?: readonly Scans[];
  readonly tips?: readonly Squares[];
  readonly ends?: readonly Squares[];
  readonly patches?: readonly Square[];
}

interface Deck {
  readonly findings: readonly Finding[];
  readonly probes: readonly Probe[];
}

const deck = (held: unknown): Deck => held as Deck;
const PATTERNED = deck(pattern);
const [SLANT, ENDS, BRUSH] = [deck(slant), deck(ends), deck(brush)];
/** The decks with a grey across every edge, by what they ask. */
const EDGED: readonly (readonly [string, Deck])[] = [
  ['pen', deck(pen)],
  ['kinds', deck(kinds)],
  ['inset', deck(inset)],
  ['ends', ENDS],
  ['heads', deck(heads)],
  ['least', deck(least)],
  ['place', deck(place)],
  ['corner', deck(corner)],
  ['brush', BRUSH],
  ['fillEdge', deck(fillEdge)],
  ['fillCorner', deck(fillCorner)],
];
const ALL = [...EDGED, ['slant', SLANT] as const];

/** Some pixels of a picture, and PowerPoint's greys for them row by row. */
interface Kept {
  readonly what: string;
  readonly box: PixelBox;
  readonly greys: readonly number[];
}

const keptSquare = ({ left, top, side, greys }: Square, i: number): Kept => ({
  what: `square ${String(i)}`,
  box: [left, top, left + side, top + side],
  greys: greys.split(' ').flatMap((run) => {
    const [grey = '', count = '1'] = run.split('*');
    return Array<number>(Number(count)).fill(parseInt(grey, 16));
  }),
});

/** The pixels across every edge of a table, half way along a cell. */
const edgesOf = ({ scans = [] }: Probe, width: number): readonly Kept[] =>
  scans
    .filter((one) => one.width === width)
    .flatMap(({ across, down }) => {
      const middle = (edges: Scans['across']): number =>
        Math.floor(((edges[1]?.[0] ?? NaN) + (edges[2]?.[0] ?? NaN)) / 2);
      const [col, row] = [middle(across), middle(down)];
      return [
        ...across.map(([, first = NaN, ...greys], i): Kept => ({
          what: `edge ${String(i)} across`,
          box: [first, row, first + greys.length, row + 1],
          greys,
        })),
        ...down.map(([, first = NaN, ...greys], i): Kept => ({
          what: `edge ${String(i)} down`,
          box: [col, first, col + 1, first + greys.length],
          greys,
        })),
      ];
    });

/** The pixels about the ends of a table's lines. */
const endsOf = ({ tips = [], ends: slanted = [] }: Probe, width: number): readonly Kept[] =>
  [...tips, ...slanted]
    .filter((one) => one.width === width)
    .flatMap(({ patches }) => patches.map(keptSquare));

/* -------------------------------------------------------------------------- */
/* pictures                                                                   */
/* -------------------------------------------------------------------------- */

const SLIDE = { cx: 12192000, cy: 6858000 };
const WIDTHS = [960, 1280, 1920, 2560, 3840] as const;
/** The width at which a pattern's pixel is one of the picture's. */
const PATTERN_WIDTH = 1280;
const sizeOf = (width: number) => ({ width, height: (width * 9) / 16 });

/**
 * Tables in a browser: drawn for its pixels or for no scale, and moved back by so many halves of a
 * sample's cell.
 */
function drawn(
  probes: readonly Probe[],
  width: number,
  { forPixels = true, back = 0 } = {},
): Promise<Raster> {
  const { height } = sizeOf(width);
  const slide = slideOf(probes.map(({ xml }) => xml).join(''));
  const size = forPixels ? { width, height } : {};
  const sized = forPixels ? '<svg ' : `<svg width="${String(width)}" height="${String(height)}" `;
  const origin = HALF_CELL.map((part) => String((back * part * SLIDE.cx) / width)).join(' ');
  const svg = renderSlide(slide, SLIDE, { idPrefix: 't', ...size })
    .replace('<svg ', sized)
    .replace('viewBox="0 0', `viewBox="${origin}`);
  return rasterOf(svg, width, height);
}

const sum = (values: readonly number[]): number => values.reduce((a, b) => a + b, 0);

/** Between two tables, for the borders outside their boxes, in EMU. */
const ROOM = 10 * EMU_PER_POINT;

/** The tables on as few slides as hold them at their places without two of them meeting. */
function slidesOf(probes: readonly Probe[]): readonly (readonly Probe[])[] {
  const boxOf = ({ xml }: Probe): readonly number[] => {
    const place = /<a:off x="(\d+)" y="(\d+)"\/><a:ext cx="(\d+)" cy="(\d+)"/.exec(xml) ?? [];
    const [x = NaN, y = NaN, cx = NaN, cy = NaN] = place.slice(1).map(Number);
    return [x, y, x + cx, y + cy];
  };
  const before = (
    [, , r = NaN, b = NaN]: readonly number[],
    [l = NaN, t = NaN]: readonly number[],
  ) => r + ROOM < l || b + ROOM < t;
  const slides: Probe[][] = [];
  for (const probe of probes) {
    const box = boxOf(probe);
    const free = slides.find((on) =>
      on.map(boxOf).every((other) => before(box, other) || before(other, box)),
    );
    if (free === undefined) slides.push([probe]);
    else free.push(probe);
  }
  return slides;
}

/* -------------------------------------------------------------------------- */
/* as PowerPoint weighs a pixel                                               */
/* -------------------------------------------------------------------------- */

/** Two greys this near are one: each figure over another is rounded once more. */
const WITHIN = 2;
/**
 * A browser rounds a dash of one rail about its two sides, each on the row of samples up to three
 * sixteenths past it.
 */
const ROUNDED_ON = (3 / 16) * 255;
const withinOf = ({ id }: Probe): number => (/dash-round-\d/.test(id) ? ROUNDED_ON : WITHIN);

/**
 * The pixels of a table that are not as PowerPoint drew them, at the scale it is drawn for or at
 * none.
 */
const strayFrom = (probe: Probe, forPixels = true, lay = wholeLines): readonly string[] =>
  WIDTHS.flatMap((width) => {
    const size = forPixels ? sizeOf(width) : {};
    const { node } = slideNode(slideOf(probe.xml), SLIDE, { idPrefix: 't', ...size });
    const layers = lay(layersOf(node, width, forPixels ? { on: HALF_CELL } : {}));
    return [...edgesOf(probe, width), ...endsOf(probe, width)].flatMap(({ what, box, greys }) => {
      const off = furthest(greys, sampled(layers, box));
      if (off <= withinOf(probe)) return [];
      return [`${probe.id} at ${String(width)}, ${what}: ${off.toFixed(1)}`];
    });
  });

describe('a table, weighed as PowerPoint weighs a pixel', () => {
  it.each(ALL)('is what PowerPoint drew of every one of "%s"', (_, { probes }) => {
    expect(probes.flatMap((probe) => strayFrom(probe))).toEqual([]);
  });

  it('shows a seam in a line with a head, and else where dashes under a pixel apart are in two nodes', () => {
    const headless = ALL.flatMap(([, { probes }]) => probes).filter(
      ({ xml }) => !/<a:(head|tail)End type="(?!none)/.test(xml),
    );
    expect(headless.length).toBeGreaterThan(200);
    const seamed = headless.filter((probe) => strayFrom(probe, true, (nodes) => nodes).length > 0);
    expect(seamed.map(({ id }) => id)).toEqual(['l-dash-square-0.1']);
  });

  it('is told from what every rival reading would draw', () => {
    const findings = [...ALL.map(([, one]) => one), PATTERNED].flatMap((one) => one.findings);
    expect(tallyOf(findings)).toEqual({ questions: 17, rivals: 59, open: [] });
  });
});

/* -------------------------------------------------------------------------- */
/* in a browser                                                               */
/* -------------------------------------------------------------------------- */

/**
 * Half a sample down a pixel, in greys: as far as one side of a figure, or one end of a dash, may be
 * weighed from PowerPoint's.
 */
const HALF_SAMPLE = 255 / 8;

/** What the browser dashes a table's lines with: its pen's width, and each dash and gap as seen. */
interface Dashing {
  readonly pen: number;
  readonly lengths: readonly number[];
}

/** That in pixels, with the round caps that make every dash as much longer as the pen is wide. */
function dashingOf({ xml }: Probe, width: number): Dashing | null {
  const markup = renderSlide(slideOf(xml), SLIDE, { idPrefix: 't', ...sizeOf(width) });
  const [, pen, cap, dashes] =
    /stroke-width="([\d.]+)" stroke-linecap="(\w+)" stroke-dasharray="([\d. ]+)"/.exec(markup) ??
    [];
  if (dashes === undefined) return null;
  const inPixels = (emu: number): number => (emu * width) / SLIDE.cx;
  const more = cap === 'round' ? Number(pen) : 0;
  const lengths = numbers(dashes).map((length, i) => length + (i % 2 === 0 ? more : -more));
  return { pen: inPixels(Number(pen)), lengths: lengths.map((v) => inPixels(Math.abs(v))) };
}

/** The most ends of dashes that one pixel along a line holds. */
function endsInPixel(lengths: readonly number[]): number {
  const from = lengths.map((_, i) => {
    let ends = 0;
    for (let at = 0; at < 1; ends += 1) at += lengths[(i + ends) % lengths.length] ?? NaN;
    return ends;
  });
  return Math.max(...from);
}

/** The edges of a table that a picture does not have as dark as PowerPoint has them. */
function strayEdges(probe: Probe, width: number, picture: Raster): readonly string[] {
  const dashing = dashingOf(probe, width);
  const within = dashing === null ? WITHIN : endsInPixel(dashing.lengths) * HALF_SAMPLE;
  return edgesOf(probe, width).flatMap(({ what, box, greys }) => {
    const ours = greysOf(picture, box);
    // A dash under a pixel wide is stroked a whole one wide, and as much fainter.
    const isSpread = dashing !== null && dashing.pen < 1;
    const off = isSpread ? Math.abs(sum(greys) - sum(ours)) : furthest(greys, ours);
    return off <= within ? [] : [`${probe.id} at ${String(width)}, ${what}: ${off.toFixed(1)}`];
  });
}

/**
 * Tables that say nothing of the scale they are drawn for: PowerPoint draws nothing of the first five and
 * keeps the next two either way at every width, and the others' dashes are as near without one.
 */
const UNTOLD = [
  ...['b-0', 'b-dash-0', 'b-slant-0', 'b-hatch-0', 'l-inset-dash-0.05'],
  ...['s-dot-1', 's-dash-round-3'],
  ...['k-dash-1.5', 'p-dash-round-3', 'i-dash-round-3', 'a-dash-1', 'a-dash-3'],
  ...['l-dash-1678-emu', 'l-inset-dash-0.1'],
];

describe('a table in a browser', () => {
  it.each(EDGED)('has every edge of "%s" as dark as PowerPoint has it', async (_, { probes }) => {
    const stray: string[] = [];
    for (const slide of slidesOf(probes)) {
      for (const width of WIDTHS) {
        const picture = await drawn(slide, width);
        stray.push(...slide.flatMap((probe) => strayEdges(probe, width, picture)));
      }
    }
    expect(stray).toEqual([]);
  });

  it.each(ALL)('is not as PowerPoint drew it, for no scale: "%s"', async (_, { probes }) => {
    const alike = new Set(probes.filter((probe) => strayFrom(probe, false).length === 0));
    for (const slide of slidesOf([...alike])) {
      for (const width of WIDTHS) {
        const picture = await drawn(slide, width, { forPixels: false });
        for (const probe of slide) {
          if (strayEdges(probe, width, picture).length > 0) alike.delete(probe);
        }
      }
    }
    const untold = probes.filter(({ id }) => UNTOLD.includes(id));
    expect([...alike].map(({ id }) => id)).toEqual(untold.map(({ id }) => id));
  });

  it('is nearest PowerPoint where a slant, a point and a round lie half a cell on', async () => {
    const totals = new Map([1, 0, -1].map((back) => [back, 0]));
    for (const slide of [SLANT, ENDS, BRUSH].flatMap(({ probes }) => slidesOf(probes))) {
      for (const width of WIDTHS) {
        for (const [back, total] of totals) {
          const picture = await drawn(slide, width, { back });
          const off = slide
            .flatMap((probe) => endsOf(probe, width))
            .map(({ box, greys }) => sum(apartOf(greys, greysOf(picture, box))));
          totals.set(back, total + sum(off));
        }
      }
    }
    const [behind = NaN, on = NaN, past = NaN] = totals.values();
    expect(on).toBeLessThan(behind);
    expect(on).toBeLessThan(past);
  });

  it('starts a pattern at the slide, whatever it fills and however that is placed', async () => {
    expect(PATTERNED.probes).toHaveLength(14);
    const stray: string[] = [];
    for (const slide of slidesOf(PATTERNED.probes)) {
      const picture = await drawn(slide, PATTERN_WIDTH);
      for (const { id, patches = [] } of slide) {
        for (const { box, greys } of patches.map(keptSquare)) {
          const off = furthest(greys, greysOf(picture, box));
          if (off > (id === 'h-line-slanted' ? HALF_SAMPLE : WITHIN)) {
            stray.push(`${id}: ${off.toFixed(1)}`);
          }
        }
      }
    }
    expect(stray).toEqual([]);
  });
});
