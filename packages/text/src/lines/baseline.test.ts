import { describe, expect, it } from 'vitest';

import spacing from '../../../../corpus/ground-truth/line-spacing.json' with { type: 'json' };
import fixture from '../../../../corpus/ground-truth/text-rendering.json' with { type: 'json' };
import { TextError } from '../errors.js';

import {
  CENTRED_SPLIT,
  FACE_BOX_PX,
  baselineDrop,
  createFaceBoxProbe,
  lastLineHeight,
  naturalDescent,
  sharedSplit,
  type FaceBox,
} from './baseline.js';
import { NATURAL_LINE_FACTOR, blockHeight, lineAdvance, type LineSpacing } from './line-model.js';
import type { MeasuringContext } from '../runs/measure.js';

/* -------------------------------------------------------------------------- */
/* the fixture                                                                */
/* -------------------------------------------------------------------------- */

interface BaselineRow {
  readonly probe: string;
  readonly face: string;
  readonly size: number;
  readonly sizes: readonly number[];
  readonly lineHeight: number;
  readonly drop: number;
  readonly share: number;
}

const rows = fixture.powerpoint.baseline.rows as readonly BaselineRow[];
const faces = fixture.browser.faces as Readonly<
  Record<string, { ascent: number; descent: number; baselineShare: number }>
>;

/** One EMF logical unit is a six-hundredth of an inch, which is 0.12pt. */
const UNIT_PT = 72 / 600;

function boxOf(face: string): FaceBox {
  const box = faces[face];
  if (box === undefined) throw new Error(`the fixture has no browser metrics for ${face}`);
  return { ascent: box.ascent, descent: box.descent, ideographic: 0 };
}

/** The score of a candidate over the fixture's rows, for a test name. */
function scoreOf(predict: (row: BaselineRow) => number): string {
  const hits = rows.filter((row) => Math.abs(predict(row) - row.drop) <= UNIT_PT).length;
  return `${String(hits)}/${String(rows.length)}`;
}

describe('the baseline inside a line box', () => {
  it(`is the face's own share of the box, ${scoreOf((row) => baselineDrop(row.lineHeight, row.size, boxOf(row.face)))}`, () => {
    expect(rows.length).toBeGreaterThan(30);
    for (const row of rows) {
      expect(
        Math.abs(baselineDrop(row.lineHeight, row.size, boxOf(row.face)) - row.drop),
        `${row.probe}: ${String(row.drop)}pt measured`,
      ).toBeLessThanOrEqual(UNIT_PT);
    }
  });

  it(`is not the CSS half-leading model, ${scoreOf((row) => {
    const box = boxOf(row.face);
    return (row.lineHeight - (box.ascent + box.descent) * row.size) / 2 + box.ascent * row.size;
  })}`, () => {
    // The reading every browser implements, and the one a renderer written by
    // hand uses. It is wrong by more than a fifth of a line on Courier New.
    const misses = rows.filter((row) => {
      const box = boxOf(row.face);
      const css =
        (row.lineHeight - (box.ascent + box.descent) * row.size) / 2 + box.ascent * row.size;
      return Math.abs(css - row.drop) > UNIT_PT;
    });
    expect(misses.length).toBeGreaterThan(20);
  });

  it('is not the ascent measured down from the top of the box', () => {
    const misses = rows.filter(
      (row) => Math.abs(boxOf(row.face).ascent * row.size - row.drop) > UNIT_PT,
    );
    expect(misses.length).toBeGreaterThan(30);
  });

  it('is not a face-independent fraction of the box', () => {
    const misses = rows.filter((row) => Math.abs(row.lineHeight * 0.81 - row.drop) > UNIT_PT);
    expect(misses.length).toBeGreaterThan(10);
  });

  it('agrees with the share the fixture recorded per face', () => {
    for (const [face, box] of Object.entries(faces)) {
      const above = 1 - naturalDescent(1, boxOf(face)) / NATURAL_LINE_FACTOR;
      expect(above, face).toBeCloseTo(box.baselineShare, 6);
    }
  });
});

/** One spacing of one face in experiment T15: two lines, in points. */
interface SpacedRow {
  readonly face: string;
  readonly size: number;
  readonly pct?: number;
  readonly pts?: number;
  readonly drop: number;
  readonly block: number;
}

const spacedRows = spacing.rows as readonly SpacedRow[];
const spacedBoxes = new Map(
  (
    spacing.faces as readonly {
      face: string;
      ascent: number;
      descent: number;
      dividedAt?: number;
    }[]
  ).map(({ face, ascent, descent, dividedAt }): [string, FaceBox] => [
    face,
    dividedAt === undefined
      ? { ascent, descent, ideographic: 0 }
      : { ascent: 1 - dividedAt, descent: dividedAt, ideographic: 0 },
  ]),
);
const spacedBox = (face: string): FaceBox => {
  const box = spacedBoxes.get(face);
  if (box === undefined) throw new Error(`the fixture has no box for ${face}`);
  return box;
};
const lineSpacingOf = ({ pct, pts }: SpacedRow): LineSpacing =>
  pct === undefined
    ? { kind: 'points', value: (pts ?? 0) * 100 }
    : { kind: 'percent', value: pct * 1000 };

describe('a line at a stated spacing', () => {
  const named = (row: SpacedRow): string =>
    `${row.face} ${String(row.size)}pt at ${row.pct === undefined ? `${String(row.pts)}pt` : `${String(row.pct)}%`}`;

  it('has its baseline where PowerPoint drew it, in every face', () => {
    expect(spacedRows.length).toBeGreaterThan(300);
    for (const row of spacedRows) {
      const advance = lineAdvance(row.size * 100, lineSpacingOf(row));
      const drop = baselineDrop(advance, row.size, spacedBox(row.face));
      // The export is on a 0.12 pt grid.
      expect(Math.abs(drop - row.drop), named(row)).toBeLessThanOrEqual(1.1 * UNIT_PT);
    }
  });

  it('is the last of a block as tall as PowerPoint reports', () => {
    for (const row of spacedRows) {
      const advance = lineAdvance(row.size * 100, lineSpacingOf(row));
      const last = lastLineHeight(advance, row.size, spacedBox(row.face));
      // One face's box is read off its drawing, which is no finer than the grid.
      const within = row.face === 'Gabriola' ? UNIT_PT : 0.01;
      expect(Math.abs(blockHeight(2, advance, last) - row.block), named(row)).toBeLessThan(within);
    }
  });

  it("is not divided in the face's own share, which only single spacing shows", () => {
    const off = spacedRows.filter((row) => {
      const advance = lineAdvance(row.size * 100, lineSpacingOf(row));
      const above = 1 - naturalDescent(1, spacedBox(row.face)) / NATURAL_LINE_FACTOR;
      return Math.abs(advance * above - row.drop) > 1.1 * UNIT_PT;
    });
    expect(off.length).toBeGreaterThan(250);
  });

  it('stops keeping its whole advance at four descents, a percent either side', () => {
    const edges: Readonly<Record<string, readonly [number, number]>> = {
      'Courier New': [106, 107],
      'Segoe Script': [124, 126],
      'Javanese Text': [179, 180],
    };
    for (const [face, [below, above]] of Object.entries(edges)) {
      const at = (pct: number): number => (pct / 100) * NATURAL_LINE_FACTOR * 40;
      expect(lastLineHeight(at(below), 40, spacedBox(face)), face).toBe(at(below));
      expect(lastLineHeight(at(above), 40, spacedBox(face)), face).toBeLessThan(at(above));
    }
  });
});

/** A body of T15: every string it drew with its baseline across the lines, and its height. */
interface Body {
  readonly id: string;
  readonly height?: number;
  readonly drawn: readonly (readonly [text: string, along: number, across: number])[];
}

const bodyOf = (id: string): Body => {
  const body = (spacing.bodies as unknown as readonly Body[]).find((one) => one.id === id);
  if (body === undefined) throw new Error(`the fixture has no body ${id}`);
  return body;
};

describe('a line of several faces', () => {
  type Part = readonly [face: string, sizePt: number];
  /** Two of one line, 40 pt at its largest, and what is on it at the size each part draws. */
  const LINES: readonly (readonly [id: string, pct: number, parts: readonly Part[]])[] = [
    [
      'arial-courier',
      90,
      [
        ['Arial', 40],
        ['Courier New', 40],
      ],
    ],
    [
      'arial-courier',
      200,
      [
        ['Arial', 40],
        ['Courier New', 40],
      ],
    ],
    [
      'courier-arial',
      100,
      [
        ['Courier New', 40],
        ['Arial', 40],
      ],
    ],
    [
      'arial-deep',
      100,
      [
        ['Arial', 40],
        ['MV Boli', 40],
      ],
    ],
    [
      'arial-deep-24',
      200,
      [
        ['Arial', 40],
        ['MV Boli', 24],
      ],
    ],
    [
      'gothic-arial-30',
      200,
      [
        ['MS Gothic', 40],
        ['Arial', 30],
      ],
    ],
    [
      'deep-shifted-30000',
      200,
      [
        ['Arial', 40],
        ['MV Boli', (40 * 2) / 3],
      ],
    ],
    [
      'deep-small-caps',
      200,
      [
        ['MV Boli', 32],
        ['Arial', 40],
      ],
    ],
    [
      'mark-deep-10',
      200,
      [
        ['Arial', 40],
        ['MV Boli', 40],
      ],
    ],
  ];

  it.each(LINES)('%s at %d%%: the tallest part above over the deepest below', (id, pct, parts) => {
    const { drawn, height } = bodyOf(`${id}@${String(pct)}`);
    const advance = (pct / 100) * NATURAL_LINE_FACTOR * 40;
    const split = sharedSplit(parts.map(([face, sizePt]) => ({ box: spacedBox(face), sizePt })));
    const drop = baselineDrop(advance, 40, split);
    expect(Math.abs(drop - (drawn[0]?.[2] ?? 0))).toBeLessThanOrEqual(1.1 * UNIT_PT);
    expect(blockHeight(2, advance, lastLineHeight(advance, 40, split))).toBeCloseTo(height ?? 0, 2);
  });

  it('is not divided by its largest run alone', () => {
    const { drawn } = bodyOf('arial-deep@100');
    const alone = baselineDrop(NATURAL_LINE_FACTOR * 40, 40, spacedBox('Arial'));
    expect(Math.abs(alone - (drawn[0]?.[2] ?? 0))).toBeGreaterThan(3);
  });

  it("is its face's own box where there is one face, at any size", () => {
    const box = spacedBox('Verdana');
    const split = sharedSplit([{ box, sizePt: 11 }]);
    expect(naturalDescent(18, split)).toBeCloseTo(naturalDescent(18, box), 12);
  });

  it('refuses a part with no size to count at', () => {
    expect(() => sharedSplit([{ box: spacedBox('Arial'), sizePt: -1 }])).toThrow(TextError);
    expect(() => sharedSplit([{ box: spacedBox('Arial'), sizePt: Number.NaN }])).toThrow(TextError);
  });
});

describe('a line of glyphs set across it', () => {
  it.each([80, 90, 100, 120, 150, 190, 210, 250])('is split in half at %d%%', (pct) => {
    const { ascent, descent } = spacedBox('Arial');
    const middle = baselineDrop((pct / 100) * NATURAL_LINE_FACTOR * 40, 40, CENTRED_SPLIT);
    for (const vert of ['eaVert', 'mongolianVert']) {
      const latin = bodyOf(`${vert}-${String(pct)}`).drawn[0];
      expect(latin?.[0]).toBe('ab');
      // A Latin run lies along the column with its own box centred on the middle.
      const fromLeadingEdge = middle + ((ascent - descent) / 2) * 40;
      const across =
        vert === 'eaVert'
          ? fromLeadingEdge
          : (pct / 100) * NATURAL_LINE_FACTOR * 40 - fromLeadingEdge;
      expect(Math.abs(across - (latin?.[2] ?? 0)), vert).toBeLessThanOrEqual(1.6 * UNIT_PT);
    }
  });
});

describe('what the baseline refuses', () => {
  const box = boxOf('Arial');

  it('a box that is not one', () => {
    for (const bad of [
      { ascent: 0, descent: 0, ideographic: 0 },
      { ascent: -1, descent: 1, ideographic: 0 },
      { ascent: -0.2, descent: 1, ideographic: 0 },
      { ascent: 1, descent: -0.2, ideographic: 0 },
      { ascent: Number.NaN, descent: 1, ideographic: 0 },
    ]) {
      expect(() => naturalDescent(18, bad)).toThrow(TextError);
    }
  });

  it('an advance or a size that is not a length', () => {
    expect(() => baselineDrop(-1, 18, box)).toThrow(TextError);
    expect(() => baselineDrop(Number.POSITIVE_INFINITY, 18, box)).toThrow(TextError);
    expect(() => baselineDrop(20, Number.NaN, box)).toThrow(TextError);
    expect(() => lastLineHeight(20, -1, box)).toThrow(TextError);
  });
});

describe('createFaceBoxProbe', () => {
  it('measures at a size where the browser has stopped quantising', () => {
    // 100px reads Arial's descent share as 0.2250 where it is 0.2277, which is
    // half a point out at 54pt.
    expect(FACE_BOX_PX).toBeGreaterThanOrEqual(1000);
  });

  it('reads a face box this machine actually has', () => {
    const probe = createFaceBoxProbe();
    const box = probe.box('Arial');
    expect(box.ascent).toBeGreaterThan(0.5);
    expect(box.descent).toBeGreaterThan(0.05);
  });

  it('reads the ideographic baseline as a drop below the alphabetic one', () => {
    // Canvas reports it as a negative offset. A probe that kept that sign would
    // read every face as zero and stand each upright glyph a whole em out.
    const box = createFaceBoxProbe().box('Arial');
    expect(box.ideographic).toBeGreaterThan(0.05);
    expect(box.ideographic).toBeLessThan(0.5);
  });

  it('refuses a face the browser reports no box for', () => {
    const blank: MeasuringContext = {
      font: '',
      letterSpacing: '0px',
      fontKerning: 'normal',
      measureText: () => ({
        width: 0,
        fontBoundingBoxAscent: 0,
        fontBoundingBoxDescent: 0,
        ideographicBaseline: 0,
      }),
    };
    expect(() => createFaceBoxProbe(blank).box('Blank')).toThrow(TextError);
  });

  it('gives the same box twice, from the cache', () => {
    const probe = createFaceBoxProbe();
    expect(probe.box('Georgia')).toEqual(probe.box('Georgia'));
  });

  it('refuses a family that cannot be written into a CSS shorthand', () => {
    expect(() => createFaceBoxProbe().box('has "quotes"')).toThrow(TextError);
  });

  it('measures Arial close to what PowerPoint drew', () => {
    // The browser's own box, within a pixel of where PowerPoint put a 54pt baseline.
    const measured = rows.find((row) => row.probe === 'base-Arial-54');
    expect(measured).toBeDefined();
    const probe = createFaceBoxProbe();
    const drop = baselineDrop(measured?.lineHeight ?? 0, 54, probe.box('Arial'));
    expect(Math.abs(drop - (measured?.drop ?? 0))).toBeLessThanOrEqual(0.5);
  });
});
