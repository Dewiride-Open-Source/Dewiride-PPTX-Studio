import { describe, expect, it } from 'vitest';

import fixture from '../../../../corpus/ground-truth/text-rendering.json' with { type: 'json' };
import spacing from '../../../../corpus/ground-truth/line-spacing.json' with { type: 'json' };
import { TextError } from '../errors.js';
import { wordArtCell } from '../frames/frame.js';
import { CENTRED_SPLIT, naturalDescent, type BaselineSplit } from '../lines/baseline.js';

import {
  APPROXIMATE_FACE_RULES,
  MEASURED_FACE_RULES,
  columnHighlightReach,
  faceRules,
  hasFaceRules,
  highlightReach,
  strikeRules,
  underlineRules,
  type DrawnRule,
  type FaceRules,
  type RuledRun,
  type Strike,
  type Underline,
} from './decoration.js';

/* -------------------------------------------------------------------------- */
/* the fixture                                                                */
/* -------------------------------------------------------------------------- */

interface Rule {
  readonly offset: number;
  readonly thickness: number;
  readonly left: number;
  readonly right: number;
  readonly offsetEm: number;
  readonly thicknessEm: number;
}

interface DecRow {
  readonly probe: string;
  readonly face: string;
  readonly size: number;
  readonly glyphRight: number | null;
  readonly rules: readonly Rule[];
}

interface FaceRow {
  readonly probe: string;
  readonly kind: 'u' | 's';
  readonly face: string;
  readonly size: number;
  readonly offsetEm: number;
  readonly thicknessEm: number;
  readonly chromiumOffsetEm: number;
  readonly chromiumThicknessEm: number;
}

const decoration = fixture.powerpoint.decoration as readonly DecRow[];
const faceRows = fixture.powerpoint.decorationFace as readonly FaceRow[];

/** Half a point, which at 1920 pixels over a 960pt slide is one pixel. */
const PIXEL_PT = 0.5;

function rowFor(probe: string): DecRow {
  const row = decoration.find((entry) => entry.probe === probe);
  if (row === undefined) throw new Error(`the fixture has no probe ${probe}`);
  return row;
}

describe('the measured table', () => {
  it('holds every face the fixture measured, and the same numbers', () => {
    for (const row of faceRows) {
      const rules = MEASURED_FACE_RULES[row.face];
      expect(rules, row.face).toBeDefined();
      const measured = row.kind === 'u' ? rules?.underline : rules?.strike;
      expect(measured?.offset, row.probe).toBeCloseTo(row.offsetEm, 6);
      expect(measured?.thickness, row.probe).toBeCloseTo(row.thicknessEm, 6);
    }
  });

  it('does not agree with what the browser draws for any face', () => {
    // The finding that decides the implementation: `text-decoration` is 0 of 16
    // on the offset and 0 of 16 on the thickness, so both rules are drawn.
    for (const row of faceRows) {
      const offsets = Math.abs(row.offsetEm - row.chromiumOffsetEm) * row.size;
      const thicknesses = Math.abs(row.thicknessEm - row.chromiumThicknessEm) * row.size;
      expect(Math.max(offsets, thicknesses), row.probe).toBeGreaterThan(PIXEL_PT);
    }
  });

  it('cannot be replaced by one offset for every face', () => {
    const arial = MEASURED_FACE_RULES['Arial'];
    const differ = faceRows.filter((row) => {
      const mine = row.kind === 'u' ? arial?.underline : arial?.strike;
      return Math.abs((mine?.offset ?? 0) - row.offsetEm) * row.size > PIXEL_PT;
    });
    expect(differ.length).toBeGreaterThanOrEqual(8);
  });
});

describe('faceRules', () => {
  it('answers for a measured face', () => {
    expect(faceRules('Georgia').underline.offset).toBeCloseTo(0.086167, 6);
    expect(hasFaceRules('Georgia')).toBe(true);
  });

  it('refuses a face nobody measured, rather than guessing', () => {
    expect(hasFaceRules('Wingdings')).toBe(false);
    expect(() => faceRules('Wingdings')).toThrow(TextError);
  });

  it('offers an approximation under a name that says what it is', () => {
    expect(APPROXIMATE_FACE_RULES).toEqual(MEASURED_FACE_RULES['Arial']);
  });
});

const ARIAL_BOX: BaselineSplit = { ascent: 0.9053, descent: 0.2119 };

/** The rules under one run of Arial, with no neighbour to share them. */
const alone = (kind: Underline | undefined, sizePt: number): readonly DrawnRule[] =>
  underlineRules(kind, [
    {
      rules: faceRules('Arial'),
      sizePt,
      risePt: 0,
      belowPt: naturalDescent(sizePt, ARIAL_BOX),
      widthPt: 10,
      shifted: false,
    },
  ]);

describe('underlineRules', () => {
  it('draws nothing for none and for an absent value', () => {
    expect(alone(undefined, 40)).toEqual([]);
    expect(alone('none', 40)).toEqual([]);
  });

  it('draws nothing under nothing', () => {
    const run: RuledRun = {
      rules: faceRules('Arial'),
      sizePt: 40,
      risePt: 0,
      belowPt: 9,
      widthPt: 0,
      shifted: false,
    };
    expect(underlineRules('sng', [])).toEqual([]);
    expect(underlineRules('sng', [], true)).toEqual([]);
    expect(underlineRules('sng', [run])).toEqual([]);
  });

  it.each([18, 40, 66])('puts a single rule where PowerPoint did at %ipt', (size) => {
    const measured = rowFor(`dec-u-sng-${String(size)}`);
    const drawn = alone('sng', measured.size);
    const first = drawn[0];
    const seen = measured.rules[0];
    expect(drawn.length).toBe(1);
    expect(Math.abs((first?.top ?? 0) - (seen?.offset ?? 0))).toBeLessThanOrEqual(PIXEL_PT);
    expect(Math.abs((first?.thickness ?? 0) - (seen?.thickness ?? 0))).toBeLessThanOrEqual(
      PIXEL_PT,
    );
  });

  it.each([18, 40, 66])('puts a double rule where PowerPoint did at %ipt', (size) => {
    const measured = rowFor(`dec-u-dbl-${String(size)}`);
    const drawn = alone('dbl', measured.size);
    expect(drawn.length).toBe(2);
    measured.rules.forEach((seen, index) => {
      expect(Math.abs((drawn[index]?.top ?? 0) - seen.offset), measured.probe).toBeLessThanOrEqual(
        PIXEL_PT,
      );
      expect(
        Math.abs((drawn[index]?.thickness ?? 0) - seen.thickness),
        `${measured.probe} thickness`,
      ).toBeLessThanOrEqual(PIXEL_PT);
    });
  });

  it.each([18, 40, 66])('puts a heavy rule where PowerPoint did at %ipt', (size) => {
    const measured = rowFor(`dec-u-heavy-${String(size)}`);
    const drawn = alone('heavy', measured.size);
    const first = drawn[0];
    const seen = measured.rules[0];
    expect(drawn.length).toBe(1);
    expect(Math.abs((first?.top ?? 0) - (seen?.offset ?? 0))).toBeLessThanOrEqual(PIXEL_PT);
    expect(Math.abs((first?.thickness ?? 0) - (seen?.thickness ?? 0))).toBeLessThanOrEqual(
      PIXEL_PT,
    );
  });

  it('is not the same rule for every value', () => {
    const single = alone('sng', 40)[0];
    const heavy = alone('heavy', 40)[0];
    expect(heavy?.thickness).toBeGreaterThan(single?.thickness ?? 0);
    expect(heavy?.top).toBeLessThan(single?.top ?? 0);
  });

  it('scales with the size rather than being a fixed length', () => {
    const small = alone('sng', 20)[0];
    const large = alone('sng', 40)[0];
    expect(large?.top).toBeCloseTo(2 * (small?.top ?? 0), 10);
    expect(large?.thickness).toBeCloseTo(2 * (small?.thickness ?? 0), 10);
  });

  it('carries the pattern each value asks for', () => {
    expect(alone('dotted', 40)[0]?.pattern).toBe('dotted');
    expect(alone('dash', 40)[0]?.pattern).toBe('dashed');
    expect(alone('wavy', 40)[0]?.wavy).toBe(true);
    expect(alone('sng', 40)[0]?.pattern).toBe('solid');
  });

  it('refuses a size that is not one', () => {
    expect(() => alone('sng', 0)).toThrow(TextError);
    expect(() => alone('sng', Number.NaN)).toThrow(TextError);
  });
});

describe('strikeRules', () => {
  const rules = faceRules('Arial');

  it('draws nothing for noStrike and for an absent value', () => {
    expect(strikeRules(undefined, 40, rules)).toEqual([]);
    expect(strikeRules('noStrike', 40, rules)).toEqual([]);
  });

  it.each([18, 40, 66])('puts a single strike where PowerPoint did at %ipt', (size) => {
    const measured = rowFor(`dec-s-sngStrike-${String(size)}`);
    const drawn = strikeRules('sngStrike', measured.size, rules);
    expect(Math.abs((drawn[0]?.top ?? 0) - (measured.rules[0]?.offset ?? 0))).toBeLessThanOrEqual(
      PIXEL_PT,
    );
  });

  it.each([18, 40, 66])('puts a double strike where PowerPoint did at %ipt', (size) => {
    const measured = rowFor(`dec-s-dblStrike-${String(size)}`);
    const drawn = strikeRules('dblStrike', measured.size, rules);
    expect(drawn.length).toBe(2);
    measured.rules.forEach((seen, index) => {
      expect(Math.abs((drawn[index]?.top ?? 0) - seen.offset), measured.probe).toBeLessThanOrEqual(
        PIXEL_PT,
      );
    });
  });

  it('sits above the baseline, unlike an underline', () => {
    expect(strikeRules('sngStrike', 40, rules)[0]?.top).toBeLessThan(0);
  });

  it('refuses a value that is not an ST_TextStrikeType', () => {
    expect(() => strikeRules('sngstrike' as Strike, 40, rules)).toThrow(TextError);
  });
});

/* -------------------------------------------------------------------------- */
/* a line of several runs                                                     */
/* -------------------------------------------------------------------------- */

/** One T15 body: the runs of one line, and what PowerPoint painted under or behind them. */
interface SetBody {
  readonly id: string;
  readonly attrs: string;
  readonly xml: string;
  readonly drawn: readonly (readonly [text: string, along: number, across: number])[];
  readonly painted: readonly (readonly [
    color: string,
    from: number,
    to: number,
    top: number,
    bottom: number,
  ])[];
}

interface SetFace extends BaselineSplit {
  readonly face: string;
  readonly rules?: FaceRules;
}

const bodies = new Map(
  (spacing.bodies as unknown as readonly SetBody[]).map((body) => [body.id, body]),
);
const faces = new Map((spacing.faces as readonly SetFace[]).map((face) => [face.face, face]));

/** One run of a body: what it is written as, and where it starts. */
interface SetRun {
  readonly face: SetFace;
  readonly asked: number;
  readonly drawnAt: number;
  readonly shift: number;
  readonly underline: Underline | undefined;
  readonly from: number;
}

/** The first line of a body whose runs PowerPoint each drew in one stretch. */
function lineOf(id: string): { body: SetBody; runs: readonly SetRun[]; turned: boolean } {
  const body = bodies.get(id);
  if (body === undefined) throw new Error(`no body ${id}`);
  const first = /<a:p>.*?<\/a:p>/.exec(body.xml)?.[0] ?? '';
  const written = [...first.matchAll(/<a:rPr([^>]*)>.*?<a:latin typeface="([^"]*)"/g)];
  const runs = written.map(([, attrs = '', name = ''], index): SetRun => {
    const stated = (attr: string): string | undefined =>
      new RegExp(` ${attr}="([^"]*)"`).exec(attrs)?.[1];
    const face = faces.get(name);
    const from = body.drawn[index]?.[1];
    if (face === undefined || from === undefined) throw new Error(`${id} has no run ${name}`);
    const asked = Number(stated('sz')) / 100;
    const shift = Number(stated('baseline') ?? 0) / 100000;
    return {
      face,
      asked,
      drawnAt: shift === 0 ? asked : (asked * 2) / 3,
      shift,
      underline: stated('u') as Underline | undefined,
      from,
    };
  });
  return { body, runs, turned: body.attrs.includes('eaVert') };
}

/** The middle of a turned line, and how far below it a run's own baseline lies. */
const middleOf = (runs: readonly SetRun[]): number =>
  0.6 * Math.max(...runs.map(({ drawnAt }) => drawnAt));
const sinkOf = ({ face, drawnAt }: SetRun): number => ((face.ascent - face.descent) / 2) * drawnAt;

/** A unit of PowerPoint's drawing, in points, which the fixture's edges are rounded to. */
const UNIT_PT = 0.12;

describe('a rule that neighbours share', () => {
  /** What is measured from: the baseline of the line's level text, or the middle of a turned one. */
  const originOf = ({ body, runs, turned }: ReturnType<typeof lineOf>): number => {
    const level = runs.findIndex(({ shift }) => shift === 0);
    const at = Math.max(0, level);
    const across = body.drawn[at]?.[2] ?? 0;
    return turned ? middleOf(runs) : across + (runs[at]?.shift ?? 0) * (runs[at]?.asked ?? 0);
  };

  const ruledRuns = ({ body, runs, turned }: ReturnType<typeof lineOf>): readonly RuledRun[] =>
    runs.map((run, index) => {
      const { face, asked, drawnAt, shift, from } = run;
      if (face.rules === undefined) throw new Error(`no rules for ${face.face}`);
      const to = runs[index + 1]?.from ?? body.painted[0]?.[2] ?? 0;
      const sizePt = shift === 0 ? asked : drawnAt;
      const sunkPt = turned ? sinkOf(run) : 0;
      return {
        rules: face.rules,
        sizePt,
        risePt: shift * asked - sunkPt,
        belowPt: naturalDescent(sizePt, turned ? CENTRED_SPLIT : face) - sunkPt,
        widthPt: to - from,
        shifted: shift !== 0,
      };
    });

  it.each([
    'ruled-sizes-long',
    'ruled-sizes-short',
    'ruled-faces',
    'ruled-heavy',
    'ruled-dbl',
    'ruled-sup-beside',
    'ruled-sup-between',
    'ruled-sup-alone',
    'ruled-sups-falling',
    'ruled-sups-rising',
    'ruled-turned-kanji-first',
    'ruled-turned-kanji-last',
    'ruled-turned-sizes',
    'ruled-turned-faces',
    'ruled-turned-sup',
    'ruled-turned-sup-alone',
    'ruled-kept',
    'ruled-kept-heavy',
    'ruled-kept-dbl',
    'ruled-kept-sup',
    'ruled-kept-beside',
    'ruled-kept-turned',
  ])('lies where PowerPoint drew the one of %s', (id) => {
    const line = lineOf(id);
    const origin = originOf(line);
    const rules = underlineRules(line.runs[0]?.underline, ruledRuns(line), line.turned);
    expect(rules).toHaveLength(line.body.painted.length);
    line.body.painted.forEach(([, , , top, bottom], index) => {
      const rule = rules[index];
      expect(Math.abs(origin + (rule?.top ?? 0) - top)).toBeLessThan(1.7 * UNIT_PT);
      expect(Math.abs(origin + (rule?.top ?? 0) + (rule?.thickness ?? 0) - bottom)).toBeLessThan(
        1.7 * UNIT_PT,
      );
    });
  });
});

describe('highlightReach', () => {
  it.each([
    'lit-arial-courier@100',
    'lit-arial-deep@100',
    'lit-sup@100',
    'lit-sup-beside@100',
    'lit-turned@100',
    'lit-turned-sizes@100',
    'lit-turned-sup@100',
  ])('is the band PowerPoint filled for every run of %s', (id) => {
    const { body, runs, turned } = lineOf(id);
    const bands = new Set(body.painted.map(([, , , top]) => top));
    const lines = body.drawn.length / runs.length;
    // Level text alone on the line has one band, a turned line one for each depth of baseline.
    expect(bands.size % lines).toBe(0);
    const { abovePt, belowPt } = highlightReach(
      runs.map(({ face, drawnAt }) => ({ box: face, sizePt: drawnAt })),
      turned,
    );
    runs.forEach((run, index) => {
      const band = body.painted.find(([, from, to]) => from < run.from + 1 && run.from + 1 < to);
      const origin = turned
        ? middleOf(runs) + sinkOf(run)
        : (body.drawn[index]?.[2] ?? 0) + run.shift * run.asked;
      expect(Math.abs(origin - abovePt - (band?.[3] ?? 0)), `top ${String(index)}`).toBeLessThan(
        1.7 * UNIT_PT,
      );
      expect(Math.abs(origin + belowPt - (band?.[4] ?? 0)), `foot ${String(index)}`).toBeLessThan(
        1.7 * UNIT_PT,
      );
    });
  });

  it('is nothing where the line holds nothing', () => {
    expect(highlightReach([])).toEqual({ abovePt: 0, belowPt: 0 });
  });
});

describe('columnHighlightReach', () => {
  /** Arial's advances, in font units. */
  const UNITS = { W: 1933, i: 455, ' ': 569 };
  const glyph = (
    char: keyof typeof UNITS,
    sizePt: number,
  ): { cellPt: number; widthPt: number } => ({
    cellPt: wordArtCell(sizePt, ARIAL_BOX),
    widthPt: (UNITS[char] * sizePt) / 2048,
  });

  // The last glyph of each is the mark that closes the column, as wide as a space.
  it.each([
    ['column-lit-wide', [glyph('W', 40), glyph(' ', 40)]],
    ['column-lit-narrow', [glyph('i', 40), glyph(' ', 40)]],
    ['column-lit-widths', [glyph('i', 40), glyph('W', 40), glyph(' ', 40)]],
    ['column-lit-sizes', [glyph('i', 40), glyph('W', 20), glyph(' ', 20)]],
  ] as const)('is half the band PowerPoint filled behind %s, either side', (id, glyphs) => {
    const [, , , top = 0, bottom = 0] = bodies.get(id)?.painted[0] ?? [];
    const { abovePt, belowPt } = columnHighlightReach(glyphs);
    expect(abovePt).toBe(belowPt);
    expect(Math.abs(abovePt + belowPt - (bottom - top))).toBeLessThan(1.7 * UNIT_PT);
  });

  it('is nothing where the column holds nothing', () => {
    expect(columnHighlightReach([])).toEqual({ abovePt: 0, belowPt: 0 });
  });
});

describe('the underline styles the fixture could not read', () => {
  it('draws dotted, dashed and wavy at the single rule position', () => {
    // An assumption, which ADR 0034 records: a pattern leaves no solid rail to measure.
    const single = alone('sng', 40)[0];
    for (const style of ['dotted', 'dash', 'wavy'] as Underline[]) {
      expect(alone(style, 40)[0]?.top, style).toBeCloseTo(single?.top ?? 0, 10);
    }
  });
});
