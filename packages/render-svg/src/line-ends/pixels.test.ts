/**
 * Which pixels a line, its heads and its round caps take, against C13's pictures and F2's; ADR
 * 0071.
 */

import type { PathSegment, Point } from '@pptx-studio/geometry';
import { describe, expect, it } from 'vitest';

import curved from '../../../../corpus/ground-truth/line-ends/curved.json' with { type: 'json' };
import inset from '../../../../corpus/ground-truth/line-ends/inset.json' with { type: 'json' };
import ordinary from '../../../../corpus/ground-truth/line-ends/pixels.json' with { type: 'json' };
import thin from '../../../../corpus/ground-truth/line-ends/thin.json' with { type: 'json' };
import zoom from '../../../../corpus/ground-truth/zoom.json' with { type: 'json' };
import {
  kept,
  leastEitherWay,
  unclearIn,
  type Keep,
} from '../../../../tools/ground-truth/lib/raster.js';
import { renderSlide, slideNode } from '../slide.js';
import { numbers } from '../testing/figures.js';
import {
  apartOf,
  furthest,
  greysOf,
  rasterOf,
  type PixelBox,
  type Raster,
} from '../testing/raster.js';
import { layersOf, sampled, wholeLines, type Layer } from '../testing/samples.js';
import { slideOf } from '../testing/sheet.js';
import { EMU_PER_POINT, framePoint, type Frame, type Vec } from '../transform.js';

import {
  frameOnPixels,
  growthOf,
  inPixelsOn,
  movedOver,
  sweptAlong,
  wholePixel,
} from './pixels.js';

const SLIDE = { cx: 12192000, cy: 6858000 };

const optionsFor = (width?: number) => ({
  idPrefix: 'e',
  ...(width === undefined ? {} : { width, height: (width * 9) / 16 }),
});
const markupOf = (xml: string, width?: number): string =>
  renderSlide(slideOf(xml), SLIDE, optionsFor(width));

/** A slide drawn for its pixels, or for no scale in particular. */
function drawn(xml: string, width: number, forPixels = true): Promise<Raster> {
  const height = (width * 9) / 16;
  const sized = `<svg width="${String(width)}" height="${String(height)}" `;
  const svg = forPixels ? markupOf(xml, width) : markupOf(xml).replace('<svg ', sized);
  return rasterOf(svg, width, height);
}

/* -------------------------------------------------------------------------- */
/* C13's pictures                                                             */
/* -------------------------------------------------------------------------- */

const PICTURES = [...ordinary.pictures, ...thin.pictures, ...inset.pictures];
type Picture = (typeof PICTURES)[number];

/** The width they were exported at. */
const EXPORTED = 960;

const boxOf = ({ left, top, greys }: Picture): PixelBox => [
  left,
  top,
  left + (greys[0] ?? '').length / 2,
  top + greys.length,
];
const seenIn = ({ greys }: Picture): readonly number[] =>
  greys.flatMap((row) => (row.match(/../g) ?? []).map((hex) => parseInt(hex, 16)));

/** A grey is rounded once for what a figure covers and once for what shows through it. */
const ROUNDED = 1;

/** A picture's figures as they are drawn for its pixels, or for a slide of some other width. */
const layersIn = ({ xml }: Picture, keep: Keep, width?: number): readonly Layer[] =>
  layersOf(slideNode(slideOf(xml), SLIDE, optionsFor(width)).node, EXPORTED, { keep });

/**
 * The most a line is off in PowerPoint's own samples, a corner too near its turn to tell kept
 * either way.
 */
function offInSamples(picture: Picture, lay = wholeLines): number {
  const layers = (keep: Keep): readonly Layer[] => lay(layersIn(picture, keep, EXPORTED));
  return leastEitherWay(unclearIn(layers), (keep) =>
    furthest(seenIn(picture), sampled(layers(keep), boxOf(picture))),
  );
}

/** PowerPoint's greys, and those of our figures in its samples. */
const bothOf = (picture: Picture, width?: number) => {
  const ours = sampled(layersIn(picture, kept, width), boxOf(picture));
  return { seen: seenIn(picture), ours };
};

/** How many pixels' worth of black there is. */
const inkOf = (greys: readonly number[]): number =>
  greys.reduce((sum, grey) => sum + 1 - grey / 255, 0);

/** How long a line is, or the outline of an inset pen's band, in pixels. */
function lengthOf({ xml }: Picture): number {
  const path = document.createElementNS('http://www.w3.org/2000/svg', 'path');
  path.setAttribute('d', / d="([^"]+)"/.exec(markupOf(xml))?.[1] ?? '');
  return (path.getTotalLength() * EXPORTED) / SLIDE.cx;
}

/** How many greys a browser's drawing of a line is off by in all. */
async function offInBrowser(picture: Picture, forPixels: boolean): Promise<number> {
  const ours = await drawn(picture.xml, EXPORTED, forPixels);
  return apartOf(seenIn(picture), greysOf(ours, boxOf(picture))).reduce((a, b) => a + b);
}

/** Whether a line is drawn for its pixels just as it is for no scale in particular. */
function isUnmoved({ xml }: Picture): boolean {
  const linesIn = (markup: string): string =>
    markup.slice(markup.indexOf('>')).replaceAll(' data-device=""', '');
  return linesIn(markupOf(xml, EXPORTED)) === linesIn(markupOf(xml));
}

/* -------------------------------------------------------------------------- */
/* lines of our own                                                           */
/* -------------------------------------------------------------------------- */

const BLACK = '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>';
const TRIANGLE = '<a:tailEnd type="triangle" w="lg" len="lg"/>';

/** A level line 400 points long from (100, 100), or that preset in a box as wide and flat. */
function line(w: number, ends: string, { ink = BLACK, prst = 'line' } = {}): string {
  return (
    '<p:sp><p:nvSpPr><p:cNvPr id="2" name="line"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
    '<a:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="5080000" cy="0"/></a:xfrm>' +
    `<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom><a:ln w="${String(w)}">${ink}${ends}</a:ln>` +
    '</p:spPr></p:sp>'
  );
}

const headsOf = (markup: string): readonly string[] =>
  markup.match(/<path [^>]*data-head="[^>]*>/g) ?? [];

/**
 * The most rows of a head's ink in one column, near the end of `line`, and where they are centred.
 */
function tallest(picture: Raster): { readonly rows: number; readonly centre: number } {
  const scale = picture.width / 960;
  const range = (from: number, to: number): number[] => {
    const start = Math.round(from * scale);
    return Array.from({ length: Math.round(to * scale) - start + 1 }, (_, i) => start + i);
  };
  const columns = range(480, 500).map((x) => {
    const inked = range(84, 116).filter((y) => picture.ink(x, y) >= 0.5);
    return {
      rows: inked.length,
      centre: inked.reduce((sum, y) => sum + y + 0.5, 0) / inked.length,
    };
  });
  return columns.reduce((best, one) => (one.rows > best.rows ? one : best));
}

describe('a line sampled as PowerPoint samples it', () => {
  const doubled = PICTURES.filter(({ xml }) => xml.includes('cmpd="dbl"'));
  const outlines = thin.pictures.filter(({ xml }) => xml.includes('<a:close/>'));
  const curves = thin.pictures.filter(({ xml }) =>
    /<a:cubicBezTo>|prst="(arc|curvedConnector3)"/.test(xml),
  );
  const others = new Set<Picture>([...doubled, ...outlines, ...curves]);
  const single = PICTURES.filter((picture) => !others.has(picture));

  it.each(single)('is PowerPoint\'s "$id" in every pixel', (picture) => {
    expect(offInSamples(picture)).toBeLessThanOrEqual(ROUNDED);
  });

  // It keeps a curve's control points and its chords' ends too, which puts one of a pixel's four
  // rows on the other side (ADR 0071).
  it.each(curves)('sweeps a curve along PowerPoint\'s chords: "$id"', (picture) => {
    const { seen, ours } = bothOf(picture, EXPORTED);
    expect(furthest(seen, ours)).toBeLessThanOrEqual(255 / 4);
    expect(Math.abs(inkOf(ours) - inkOf(seen))).toBeLessThan(1 / 4);
    // A pen of a pixel covers one for each that the line is long.
    expect(lengthOf(picture)).toBeGreaterThan(inkOf(seen) + 1);
  });

  it.each(curved.pictures)('fills an inset pen along them: "$id"', (picture) => {
    const { seen, ours } = bothOf(picture, EXPORTED);
    expect(furthest(seen, ours)).toBeLessThanOrEqual(255 / 4);
    // A corner kept to a sixteenth of a pixel is half of one off at the most.
    expect(Math.abs(inkOf(ours) - inkOf(seen))).toBeLessThan(lengthOf(picture) / 32);
  });

  // A shape turned by other than quarters lies where the file has it, however wide the slide is.
  const aslant = curved.pictures.filter(({ id }) => id.startsWith('b-aslant'));

  it.each(aslant)('cuts a curve no finer than PowerPoint does: "$id"', (picture) => {
    const [cut, finer] = [bothOf(picture, EXPORTED), bothOf(picture)].map(({ seen, ours }) =>
      apartOf(seen, ours).reduce((a, b) => a + b),
    );
    expect(cut).toBeLessThan(finer ?? NaN);
  });

  it('is one rail where PowerPoint draws two (ADR 0023)', () => {
    expect(doubled.map(({ id }) => id)).toEqual(['v-double']);
    for (const picture of doubled) expect(offInSamples(picture)).toBeGreaterThan(255 / 4);
  });

  it('is a stroke where PowerPoint sweeps a closed outline (ADR 0071)', () => {
    expect(outlines.map(({ id }) => id)).toEqual(['f-box', 'f-stone']);
    for (const picture of outlines) expect(offInSamples(picture)).toBeGreaterThan(255 / 4);
  });

  it('shows no seam where a head meets it, but where a slant shares a pixel with another edge', () => {
    const seamed = single
      .filter((picture) => offInSamples(picture, (layers) => layers) > ROUNDED)
      .map(({ id }) => id.replace(/-\d$/, ''));
    expect([...new Set(seamed)].toSorted()).toEqual([
      ...['a-slanted', 'a-thin', 'f-headed'],
      ...['g-slanted', 'g-slanted-wide'],
      ...['g-turned-1', 'g-turned-2', 'g-turned-headed', 'g-turned-slanted', 'g-uneven'],
      'i-headed-upended',
      ...['v-meeting', 'v-slanted'],
    ]);
  });
});

// A curve's cut is worth less than a browser's own weighing of a pixel, so samples judge it above.
describe('a line among the pixels', () => {
  it.each(PICTURES)(
    'is nearer PowerPoint\'s "$id" than where the file has it, unless that is on them',
    async (picture) => {
      const [ours, lying] = [await offInBrowser(picture, true), await offInBrowser(picture, false)];
      if (isUnmoved(picture)) expect(ours).toBe(lying);
      else expect(ours).toBeLessThan(lying);
    },
  );

  it("has a head as tall as PowerPoint's at 960 and at 240, on the line", async () => {
    const [reference, small] = [
      tallest(await drawn(line(0, TRIANGLE), 960)),
      tallest(await drawn(line(0, TRIANGLE), 240)),
    ];
    const seen = zoom.measured['marker-0'];
    expect(Math.abs(reference.rows - seen['960'].boxH)).toBeLessThanOrEqual(zoom.boxTolerancePx);
    expect(Math.abs(small.rows - seen['240'].boxH)).toBeLessThanOrEqual(zoom.boxTolerancePx);
    // One that scaled with the slide would be a quarter as tall: the pen is never under a pixel.
    expect(small.rows).toBeGreaterThan(reference.rows / 4);
    expect(Math.abs(reference.centre - 100)).toBeLessThanOrEqual(1);
    expect(Math.abs(small.centre - 25)).toBeLessThanOrEqual(1);
  });

  it('ends an open arrow on its endpoint, with no ink past it', async () => {
    const picture = await drawn(line(0, '<a:tailEnd type="arrow" w="lg" len="lg"/>'), 960);
    const inkAt = (x: number): number =>
      Array.from({ length: 33 }, (_, i) => picture.ink(x, 84 + i)).reduce((a, b) => a + b);
    expect(inkAt(498)).toBeGreaterThan(0.5);
    expect(inkAt(501)).toBeLessThan(0.05);
  });

  it('strokes an open arrow of any size to a point, round-ended and unbroken, whatever its line is', () => {
    for (const size of ['sm', 'med', 'lg'].flatMap((w) =>
      ['sm', 'med', 'lg'].map((len) => `w="${w}" len="${len}"`),
    )) {
      const markup = markupOf(
        line(38100, `<a:prstDash val="dash"/><a:bevel/><a:tailEnd type="arrow" ${size}/>`),
        960,
      );
      const [head = ''] = headsOf(markup);
      expect(markup.match(/ stroke-dasharray="/g), size).toHaveLength(1);
      expect(head, size).not.toContain(' stroke-dasharray=');
      expect(head, size).toContain(' stroke-linecap="round" stroke-linejoin="miter"');
      const [ax = NaN, ay = NaN, x = NaN, y = NaN, bx = NaN, by = NaN] = numbers(
        / d="([^"]+)"/.exec(head)?.[1],
      );
      const between = Math.atan2(ay - y, ax - x) - Math.atan2(by - y, bx - x);
      const limit = Number(/ stroke-miterlimit="([^"]+)"/.exec(head)?.[1]);
      expect(limit * Math.abs(Math.sin(between / 2)), size).toBeGreaterThan(1);
    }
  });

  it("fills a head with its line's own gradient", () => {
    const ink =
      '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs>' +
      '<a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>';
    const markup = markupOf(line(12700, TRIANGLE, { ink }), 960);
    const paint = / stroke="(url\(#[^)]+\))"/.exec(markup)?.[1] ?? 'no gradient';
    expect(headsOf(markup)).toHaveLength(1);
    expect(headsOf(markup)[0]).toContain(`fill="${paint}"`);
  });

  it('has no head on a closed path, or where the file names none', () => {
    expect(headsOf(markupOf(line(12700, TRIANGLE)))).toHaveLength(1);
    expect(headsOf(markupOf(line(12700, TRIANGLE, { prst: 'rect' })))).toEqual([]);
    expect(headsOf(markupOf(line(12700, '<a:tailEnd type="none"/>')))).toEqual([]);
  });

  it('says which of its nodes are for this scale alone', () => {
    const [headed, round, plain] = [
      line(12700, TRIANGLE),
      line(12700, '').replace('<a:ln ', '<a:ln cap="rnd" '),
      line(12700, ''),
    ];
    const marked = (xml: string, width?: number): number =>
      (markupOf(xml, width).match(/data-device/g) ?? []).length;
    expect([headed, round, plain].map((xml) => marked(xml, 960))).toEqual([1, 1, 1]);
    expect([headed, round, plain].map((xml) => marked(xml))).toEqual([0, 0, 0]);
  });
});

describe('a box on whole pixels', () => {
  const PIXEL = { x: 9525, y: 6350 };
  const frame = (turn: Partial<Frame>): Frame => ({
    ...{ x: 100001, y: 200003, cx: 1234567, cy: 765432, rot: 0, flipH: false, flipV: false },
    ...turn,
  });
  const TURNS = [{}, { rot: 90 }, { rot: 180, flipH: true }, { rot: 270, flipV: true }];
  const cornersOn = (of: Frame): readonly Vec[] =>
    [
      { x: 0, y: 0 },
      { x: of.cx, y: of.cy },
    ].map((corner) => framePoint(of, corner));

  it.each(TURNS)('has both its corners on the pixels they are nearest: %o', (turn) => {
    const written = frame(turn);
    const onto = frameOnPixels(written, PIXEL);
    if (onto === null) throw new Error('not put on pixels');
    const { rot, flipH, flipV } = onto;
    expect({ rot, flipH, flipV }).toEqual({ rot: 0, flipH: false, flipV: false, ...turn });
    cornersOn(onto).forEach((corner, i) => {
      const was = cornersOn(written)[i] ?? { x: NaN, y: NaN };
      expect(corner.x).toBeCloseTo(wholePixel(was.x, PIXEL.x, 0), 6);
      expect(corner.y).toBeCloseTo(wholePixel(was.y, PIXEL.y, 0), 6);
    });
  });

  it('is none for a shape turned by anything but quarters', () => {
    expect(frameOnPixels(frame({ rot: 30 }), PIXEL)).toBeNull();
    expect(frameOnPixels(frame({ rot: 90.001 }), PIXEL)).toBeNull();
  });

  it.each(TURNS)(
    'takes every point of a path along, half a pixel further on the slide: %o',
    (turn) => {
      const [from, to] = [frame(turn), frame({ ...turn, x: 90000, y: 210000, cy: 760000 })];
      const [a, b, c] = [
        { x: 1000, y: 2000 },
        { x: 30000, y: -4000 },
        { x: 50000, y: 60000 },
      ] as const;
      const arc = { rx: 7000, ry: 9000, largeArc: false, sweep: true };
      const path: readonly PathSegment[] = [
        { kind: 'move', to: a },
        { kind: 'line', to: b },
        { kind: 'quad', c1: c, to: a },
        { kind: 'cubic', c1: b, c2: c, to: a },
        { kind: 'arc', from: a, to: b, ...arc },
        { kind: 'close' },
      ];
      const pointsOf = (segment: PathSegment): readonly Point[] => {
        const { kind: _, ...own } = segment;
        return Object.values(own).filter((v): v is Point => typeof v === 'object');
      };
      const moved = movedOver(path, from, to, 3175);
      expect(moved.map(({ kind }) => kind)).toEqual(path.map(({ kind }) => kind));
      expect(moved[4]).toMatchObject(arc);
      const [before, after] = [path, moved].map((segments) => segments.flatMap(pointsOf));
      expect(before).toHaveLength(9);
      before?.forEach((point, i) => {
        const was = framePoint(from, point);
        const is = framePoint(to, after?.[i] ?? { x: NaN, y: NaN });
        expect(is.x).toBeCloseTo(was.x + 3175, 6);
        expect(is.y).toBeCloseTo(was.y + 3175, 6);
      });
    },
  );

  it('rounds a half away from nothing, and one that arithmetic left just under it', () => {
    const point = EMU_PER_POINT;
    expect(wholePixel(2.5 * point, point, 0)).toBe(3 * point);
    expect(wholePixel(2.5 * point - 1e-7, point, 0)).toBe(3 * point);
    expect(wholePixel(2.49 * point, point, 0)).toBe(2 * point);
    expect(wholePixel(-0.5 * point, point, point / 2)).toBe(-point / 2);
  });
});

describe('a step along a shape, in pixels of its slide', () => {
  const still: Frame = {
    ...{ x: 5000, y: -7000, cx: 800, cy: 600 },
    ...{ rot: 0, flipH: false, flipV: false },
  };

  it('is turned and mirrored as the shape is, and moved by nothing', () => {
    const [level, turned] = [still, { ...still, rot: 90, flipH: true }].map((frame) =>
      inPixelsOn(frame, { x: 100, y: 200 })({ x: 300, y: 1000 }),
    );
    expect(level).toEqual({ x: 3, y: 5 });
    // Mirrored it goes 300 back, which a quarter turn takes up, and what goes down to the left.
    expect(turned?.x).toBeCloseTo(-10, 9);
    expect(turned?.y).toBeCloseTo(-1.5, 9);
  });

  it('is in quarters of a point where no scale is named', () => {
    const step = { x: EMU_PER_POINT, y: 2 * EMU_PER_POINT };
    expect(inPixelsOn(still, null)(step)).toEqual({ x: 4, y: 8 });
  });
});

describe('what a pixel on its corner sweeps', () => {
  const PIXEL = { x: 2, y: 4 };
  const line = (...points: (readonly [number, number])[]) => points.map(([x, y]) => ({ x, y }));

  it('is half a pixel past a leg along the axis it goes further on, and to either side', () => {
    expect(sweptAlong(line([0, 0], [20, 8]), PIXEL)).toEqual([
      line([0, -2], [20, 6], [21, 8], [20, 10], [0, 2], [-1, 0]),
    ]);
    // As many pixels down as across is further down in EMU, where a pixel is taller than wide.
    expect(sweptAlong(line([0, 0], [10, 20]), PIXEL)[0]).toHaveLength(6);
    expect(sweptAlong(line([0, 0], [10, 20]), PIXEL)[0]?.[0]).toEqual({ x: 0, y: -2 });
    expect(sweptAlong(line([0, 0], [10, 21]), PIXEL)).toEqual([
      line([1, 0], [11, 21], [10, 23], [9, 21], [-1, 0], [0, -2]),
    ]);
  });

  it('is one outline for as long as a line goes on one way, and all of them wind alike', () => {
    const zigzag = line([0, 0], [20, 8], [40, 0], [44, 40], [20, 42], [18, 0]);
    const outlines = sweptAlong(zigzag, PIXEL);
    expect(outlines.map((outline) => outline.length)).toEqual([8, 6, 6, 6]);
    const windings = outlines.map((outline) =>
      Math.sign(
        outline.reduce((sum, { x, y }, i) => {
          const next = outline[(i + 1) % outline.length] ?? { x, y };
          return sum + x * next.y - next.x * y;
        }, 0),
      ),
    );
    expect(windings).toEqual([1, 1, 1, 1]);
  });
});

describe('how much larger an inset pen draws an outline', () => {
  const BY = { x: 2, y: 3 };
  const corners = (...points: (readonly [number, number])[]) => points.map(([x, y]) => ({ x, y }));
  const grown = (outline: readonly { x: number; y: number }[]) =>
    outline.map(growthOf(outline, BY));

  it('is as far each way as it is told, from the middle of the box, where every turn is one way', () => {
    const box = corners([0, 0], [100, 0], [100, 50], [0, 50]);
    const larger = corners([-2, -3], [102, -3], [102, 53], [-2, 53]);
    expect(grown(box)).toEqual(larger);
    expect(grown(box.toReversed())).toEqual(larger.toReversed());
    // A corner on a straight side turns neither way, and nor does the start said again.
    expect(grown([...box, { x: 0, y: 50 }, { x: 0, y: 25 }, { x: 0, y: 0 }])).toEqual([
      ...larger,
      ...corners([-2, 53], [-2, 25], [-2, -3]),
    ]);
    // Half way out a point is half as far from where it was.
    expect(growthOf(box, BY)({ x: 75, y: 25 })).toEqual({ x: 76, y: 25 });
  });

  it('is nothing for an outline with a hollow', () => {
    const notched = corners([0, 0], [100, 0], [100, 50], [50, 25], [0, 50]);
    expect(grown(notched)).toEqual(notched);
    expect(grown(notched.toReversed())).toEqual(notched.toReversed());
  });

  it('is nothing for one that doubles back, whichever way it lies', () => {
    for (const [x, y] of [
      [100, 0],
      [0, 100],
      [100, 33],
      [33, -100],
    ] as const) {
      const flat = corners([7, 7], [7 + x, 7 + y]);
      expect(grown(flat)).toEqual(flat);
      expect(grown([...flat, { x: 7 + x, y: 7 + y }, { x: 7, y: 7 }])).toHaveLength(4);
    }
    expect(grown(corners([7, 7]))).toEqual(corners([7, 7]));
  });

  it('takes a turn a file rounded away for none', () => {
    const almost = corners([0, 0], [50_000, 25], [100_000, 0], [100_000, 50_000], [0, 50_000]);
    expect(grown(almost)[0]).toEqual({ x: -2, y: -3 });
    const bent = corners([0, 0], [50_000, 250], [100_000, 0], [100_000, 50_000], [0, 50_000]);
    expect(grown(bent)).toEqual(bent);
  });
});
