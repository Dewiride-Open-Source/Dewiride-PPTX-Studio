/**
 * Experiment T15 - how tall a spaced block's last line is, and where every line's baseline sits.
 *
 * Each of `PROBES` is one face at one `a:lnSpc`: two lines in a text box anchored to the top, in
 * one anchored to the bottom, and in a table cell. `OUTER`, `STACKS`, `JUSTIFIED` and `BODIES` ask
 * what else moves a line. Lengths are multiples of the font size.
 */

export const EMU_PER_POINT = 12700;
/** The natural line, as a multiple of the size (T2). */
export const NATURAL = 1.2;

/** T4's six, the Office defaults, and faces whose descent is a sixth of the line to near half. */
export const FACES: readonly string[] = [
  'Arial',
  'Times New Roman',
  'Verdana',
  'Courier New',
  'Georgia',
  'Tahoma',
  'Calibri',
  'Consolas',
  'Cambria',
  'Segoe UI',
  'Impact',
  'Comic Sans MS',
  'MS Gothic',
  'Sylfaen',
  'Ink Free',
  'Segoe Print',
  'Lucida Sans Unicode',
  'MV Boli',
  'Segoe Script',
  'Microsoft Himalaya',
  'Myanmar Text',
  'Javanese Text',
  'Gabriola',
];

/** The faces PowerPoint divides by another box than the browser reports. */
export const OTHER_BOX: readonly string[] = ['Gabriola'];

export type Spacing = { readonly pct: number } | { readonly pts: number };

const PERCENTS = [50, 80, 90, 100, 101, 110, 120, 150, 200, 300];

/** The whole percents either side of four descents, where the last line stops being whole. */
const EDGES: Readonly<Record<string, readonly number[]>> = {
  'Courier New': [106, 107],
  'Ink Free': [105, 106],
  'Segoe Print': [113, 114],
  'Lucida Sans Unicode': [114, 115],
  'MV Boli': [117, 118],
  'Segoe Script': [124, 126],
  'Microsoft Himalaya': [163, 164],
  'Myanmar Text': [177, 178],
  'Javanese Text': [179, 180],
};

export interface Probe {
  readonly face: string;
  /** In points. */
  readonly size: number;
  readonly spacing: Spacing;
}

const at = (face: string, size: number, spacings: readonly Spacing[]): Probe[] =>
  spacings.map((spacing) => ({ face, size, spacing }));
const percents = (values: readonly number[]): Spacing[] => values.map((pct) => ({ pct }));

/** One deck per face, so a face the machine lacks costs one deck. */
export const PROBES: readonly Probe[] = FACES.flatMap((face) => [
  ...at(face, 40, percents([...PERCENTS, ...(EDGES[face] ?? [])])),
  ...at(
    face,
    40,
    [20, 49, 100].map((pts) => ({ pts })),
  ),
  ...(['Arial', 'Courier New'].includes(face)
    ? [12, 18, 80].flatMap((size) => at(face, size, percents([90, 100, 105, 120, 150])))
    : []),
]);

/** Two one-line paragraphs that both carry space before and after, in points. */
export interface OuterProbe {
  /** `@spcFirstLastPara`. */
  readonly kept: boolean;
  readonly anchor: 't' | 'ctr' | 'b';
  readonly before: number;
  readonly after: number;
  readonly pct: number;
}

export const OUTER: readonly OuterProbe[] = [false, true].flatMap((kept) =>
  (['t', 'ctr', 'b'] as const).flatMap((anchor) =>
    [
      { before: 30, after: 0 },
      { before: 0, after: 50 },
      { before: 30, after: 50 },
    ].flatMap((space) => [100, 200].map((pct) => ({ kept, anchor, ...space, pct }))),
  ),
);
export const OUTER_FACE = 'Arial';
export const OUTER_SIZE = 20;

/** A run's text and size, or a break's size; a break of `null` has no properties and is 18 pt. */
export type StackItem = readonly [text: string, size: number] | { readonly br: number | null };

export interface StackPara {
  readonly items: readonly StackItem[];
  /** `a:endParaRPr/@sz`; absent writes no `a:endParaRPr`. */
  readonly end?: number;
  readonly before?: Spacing;
  readonly after?: Spacing;
  readonly marker?: 'bullet' | 'number';
}

export type StackQuestion =
  'empty' | 'trailing' | 'unstated' | 'space' | 'paid' | 'marker' | 'counted';

export interface StackProbe {
  readonly id: string;
  readonly asks: StackQuestion;
  readonly paras: readonly StackPara[];
}

const br = (size: number | null = 20): StackItem => ({ br: size });
const A: StackPara = { items: [['A', 20]] };
const Z: StackPara = { items: [['Z', 20]] };
const FULL: Spacing = { pct: 100 };
const marked = (
  marker: 'bullet' | 'number',
  items: readonly StackItem[],
  end?: number,
): StackPara => ({
  items,
  marker,
  ...(end === undefined ? {} : { end }),
});
const stack = (id: string, asks: StackQuestion, ...paras: StackPara[]): StackProbe => ({
  id,
  asks,
  paras,
});

export const STACKS: readonly StackProbe[] = [
  stack('two-breaks', 'empty', { items: [['A', 20], br(10), br(40), ['B', 20]], end: 60 }, Z),
  stack('two-breaks-falling', 'empty', { items: [['A', 20], br(40), br(10), ['B', 20]] }, Z),
  stack('three-breaks', 'empty', { items: [['A', 20], br(10), br(30), br(40), ['B', 20]] }, Z),
  stack('bare-break', 'empty', { items: [['A', 20], br(10), br(null), ['B', 20]] }, Z),
  stack('break-first', 'empty', { items: [br(40), ['B', 20]] }, Z),
  stack('break-after-text', 'empty', { items: [['A', 20], br(60), ['B', 20]] }, Z),
  stack('break-last', 'trailing', { items: [['A', 20], br(40)], end: 60 }, Z),
  stack('break-last-bare', 'trailing', { items: [['A', 20], br(40)] }, Z),
  stack('break-only', 'trailing', { items: [br(40)], end: 60 }, Z),
  stack('break-only-bare', 'trailing', { items: [br(40)] }, Z),
  stack('last-of-all', 'trailing', A, { items: [['B', 20], br(40)], end: 60 }),
  stack('bare-first', 'unstated', { items: [] }, Z),
  stack('bare-between', 'unstated', { items: [['A', 40]] }, { items: [] }, Z),
  stack('bare-twice', 'unstated', { items: [['A', 40]] }, { items: [] }, { items: [] }),
  stack('bare-after-runs', 'unstated', { items: [['A', 40], br(40), ['B', 30]] }, { items: [] }),
  stack('bare-after-mark', 'unstated', { items: [['A', 40]], end: 24 }, { items: [] }),
  stack('bare-after-break', 'unstated', { items: [['A', 40], br(24)] }, { items: [] }),
  stack('before-falling', 'space', A, { items: [['B', 40], br(), ['C', 10]], before: FULL }, Z),
  stack('before-rising', 'space', A, { items: [['B', 10], br(), ['C', 40]], before: FULL }, Z),
  stack('after-falling', 'space', A, { items: [['B', 40], br(), ['C', 10]], after: FULL }, Z),
  stack('after-rising', 'space', A, { items: [['B', 10], br(), ['C', 40]], after: FULL }, Z),
  stack('after-mark', 'space', A, { items: [['B', 10]], end: 60, after: FULL }, Z),
  stack(
    'empty-points',
    'paid',
    A,
    { items: [], end: 30, before: { pts: 10 }, after: { pts: 5 } },
    Z,
  ),
  stack('empty-before', 'paid', A, { items: [], end: 30, before: FULL }, Z),
  stack('empty-after', 'paid', A, { items: [], end: 30, after: FULL }, Z),
  stack('bullet', 'marker', marked('bullet', [['A', 20]]), Z),
  stack('bullet-empty', 'marker', marked('bullet', [], 20), Z),
  stack('bullet-empty-bare', 'marker', marked('bullet', []), Z),
  stack('bullet-space', 'marker', marked('bullet', [[' ', 20]]), Z),
  stack('bullet-break-text', 'marker', marked('bullet', [br(), ['A', 20]]), Z),
  stack('bullet-break', 'marker', marked('bullet', [br()], 20), Z),
  stack(
    'number-empty',
    'counted',
    marked('number', [['A', 20]]),
    marked('number', [], 20),
    marked('number', [['B', 20]]),
  ),
  stack(
    'number-break',
    'counted',
    marked('number', [['A', 20]]),
    marked('number', [br()], 20),
    marked('number', [['B', 20]]),
  ),
];

/** Baseline to baseline, as a multiple of the size. */
export const advanceOf = ({ size, spacing }: Probe): number =>
  'pct' in spacing ? (spacing.pct / 100) * NATURAL : spacing.pts / size;

/* -------------------------------------------------------------------------- */
/* the readings                                                               */
/* -------------------------------------------------------------------------- */

/** The last line's height for an advance and the face's natural descent. */
export type LastLine = (advance: number, descent: number) => number;

const trimmed = (cap: number, reach: (descent: number) => number): LastLine => {
  return (advance, descent) => {
    const fitted = 0.75 * advance + Math.min(descent, cap);
    // A boundary the spacing lands on exactly belongs to the whole line.
    return advance <= reach(descent) + 1e-9 ? Math.max(advance, fitted) : fitted;
  };
};

/** Three quarters of the advance and the descent, which counts for a quarter of a line at most. */
export const lastLine = trimmed(NATURAL / 4, (descent) => Math.max(NATURAL, 4 * descent));

export const LAST_LINE_RIVALS: Readonly<Record<string, LastLine>> = {
  'the whole advance': (advance) => advance,
  'the whole descent': trimmed(Infinity, (descent) => Math.max(NATURAL, 4 * descent)),
  'whole up to single spacing only': trimmed(NATURAL / 4, () => NATURAL),
  "Arial's numbers for every face": (advance) =>
    trimmed(NATURAL / 4, () => NATURAL)(advance, 0.227618991),
};

/** The baseline's depth below the top of its line, given the last line's height. */
export type Baseline = (advance: number, descent: number, last: number, box: Box) => number;

export const baseline: Baseline = (_, descent, last) => last - descent;

export const BASELINE_RIVALS: Readonly<Record<string, Baseline>> = {
  "the face's share of the advance": (advance, descent) => advance * (1 - descent / NATURAL),
  'the natural descent above the next line': (advance, descent) => advance - descent,
  'three quarters down': (advance) => 0.75 * advance,
  'CSS half-leading': (advance, _, __, box) =>
    (advance - box.ascent - box.descent) / 2 + box.ascent,
};

/** What the outer spacing adds: above the first line, below the last, and to the block's height. */
export type Outer = (probe: OuterProbe) => { above: number; height: number; whole: boolean };

export const outer: Outer = ({ kept, before, after }) =>
  kept
    ? { above: before, height: before + after, whole: true }
    : { above: 0, height: 0, whole: false };

export const OUTER_RIVALS: Readonly<Record<string, Outer>> = {
  'the flag ignored': () => ({ above: 0, height: 0, whole: false }),
  'counted in the height alone': ({ kept, before, after }) => ({
    above: 0,
    height: kept ? before + after : 0,
    whole: kept,
  }),
  'the last line still trimmed': (probe) => ({ ...outer(probe), whole: false }),
};

/** The two baselines below the top of the body, in points, under a reading of the outer spacing. */
export function outerBaselines(probe: OuterProbe, rule: Outer, descent: number): [number, number] {
  const advance = (probe.pct / 100) * NATURAL;
  const last = lastLine(advance, descent);
  const { above, height, whole } = rule(probe);
  const pitch = advance * OUTER_SIZE + probe.before + probe.after;
  const block = pitch + (whole ? advance : last) * OUTER_SIZE + height;
  const start = { t: 0, ctr: (HEIGHT - block) / 2, b: HEIGHT - block }[probe.anchor];
  const first = start + above + baseline(advance, descent, last, NO_BOX) * OUTER_SIZE;
  return [first, first + pitch];
}

/** One answer to each question about a stack; `STACK_RIVALS` lists the others. */
export interface StackRules {
  /** What sizes a line with nothing on it but the break that ends it. */
  readonly empty: 'its break' | 'the break before' | 'the line before';
  /** What sizes the empty line a paragraph ends on. */
  readonly trailing: 'the mark, else the break' | 'the break' | 'the mark alone';
  /** What sizes an empty paragraph with no mark of its own. */
  readonly unstated: 'the mark before it' | 'nothing' | 'the first run before it';
  /** Whose natural line a percentage of space is a percentage of. */
  readonly space: 'the line it touches' | 'the largest line' | 'the first line';
  /** Whether an empty paragraph has its space before and after. */
  readonly paid: 'yes' | 'no';
  /** Which paragraphs draw their marker. */
  readonly marker: 'any with a character or a break' | 'every one' | 'any with text';
  /** Whether an empty paragraph takes a number. */
  readonly counted: 'no' | 'yes';
}

export const STACK_WINNERS: StackRules = {
  empty: 'its break',
  trailing: 'the mark, else the break',
  unstated: 'the mark before it',
  space: 'the line it touches',
  paid: 'yes',
  marker: 'any with a character or a break',
  counted: 'no',
};

export const STACK_RIVALS: { readonly [Q in StackQuestion]: readonly StackRules[Q][] } = {
  empty: ['the break before', 'the line before'],
  trailing: ['the break', 'the mark alone'],
  unstated: ['nothing', 'the first run before it'],
  space: ['the largest line', 'the first line'],
  paid: ['no'],
  marker: ['every one', 'any with text'],
  counted: ['yes'],
};

/** Whatever size nothing states. */
const UNSTATED = 18;

/** Each text a stack draws, markers included, with its baseline from the top; and the height. */
export function stackOf(
  { paras }: StackProbe,
  rules: StackRules,
  descent: number,
): { lines: [text: string, baseline: number][]; height: number } {
  const lines: [string, number][] = [];
  let at = 0;
  let number = 0;
  let inherited = UNSTATED;
  paras.forEach((para, index) => {
    const breaks = para.items.filter((item) => 'br' in item).map((item) => item.br ?? UNSTATED);
    const unstated = para.items.length === 0 ? inherited : UNSTATED;
    const mark = {
      'the mark, else the break': para.end ?? breaks.at(-1) ?? unstated,
      'the break': breaks.at(-1) ?? para.end ?? unstated,
      'the mark alone': para.end ?? unstated,
    }[rules.trailing];
    const sized = para.items.map((item) => ('br' in item ? (item.br ?? UNSTATED) : item[1]));
    inherited = {
      'the mark before it': para.end ?? sized.at(-1) ?? inherited,
      nothing: UNSTATED,
      'the first run before it': sized[0] ?? inherited,
    }[rules.unstated];
    const rows: { text: string; size: number }[] = [{ text: '', size: 0 }];
    for (const item of para.items) {
      const row = rows.at(-1) as (typeof rows)[number];
      if ('br' in item) rows.push({ text: '', size: 0 });
      else rows[rows.length - 1] = { text: row.text + item[0], size: Math.max(row.size, item[1]) };
    }
    rows.forEach((row, i) => {
      if (row.size > 0) return;
      const own = i === breaks.length ? mark : (breaks[i] ?? mark);
      const earlier = i === 0 ? undefined : { break: breaks[i - 1], line: rows[i - 1]?.size };
      rows[i] = {
        text: '',
        size:
          i === breaks.length || rules.empty === 'its break'
            ? own
            : ((rules.empty === 'the break before' ? earlier?.break : earlier?.line) ?? own),
      };
    });
    const sizes = rows.map((row) => row.size);
    const spaceOf = (spacing: Spacing | undefined, touching: number | undefined): number => {
      if (spacing === undefined || (para.items.length === 0 && rules.paid === 'no')) return 0;
      if ('pts' in spacing) return spacing.pts;
      const size = {
        'the line it touches': touching,
        'the largest line': Math.max(...sizes),
        'the first line': sizes[0],
      }[rules.space];
      return (spacing.pct / 100) * NATURAL * (size ?? 0);
    };
    if (index > 0) at += spaceOf(para.before, sizes[0]);
    const characters = rows.some((row) => row.text !== '');
    const drawsMarker = {
      'any with a character or a break': para.items.length > 0,
      'every one': true,
      'any with text': characters,
    }[rules.marker];
    if (para.marker === 'number' && (para.items.length > 0 || rules.counted === 'yes')) number += 1;
    rows.forEach((row, i) => {
      const y = at + baseline(NATURAL, descent, lastLine(NATURAL, descent), NO_BOX) * row.size;
      if (i === 0 && para.marker !== undefined && drawsMarker) {
        lines.push([para.marker === 'bullet' ? '•' : `${String(number)}.`, y]);
      }
      if (row.text.trim() !== '') lines.push([row.text, y]);
      at += NATURAL * row.size;
    });
    if (index < paras.length - 1) at += spaceOf(para.after, sizes.at(-1));
  });
  return { lines, height: at };
}

const NO_BOX: Box = { ascent: 0, descent: 0 };

/** The browser's font box, in ems. */
export interface Box {
  readonly ascent: number;
  readonly descent: number;
}

/* -------------------------------------------------------------------------- */
/* the markup                                                                 */
/* -------------------------------------------------------------------------- */

const emu = (points: number): string => String(Math.round(points * EMU_PER_POINT));

/** Where the two text boxes and the table sit, in points. */
export const TOP = 20;
export const HEIGHT = 500;
const WIDTH = 200;
const LEFTS = [20, 240, 480] as const;
/** The cell's paint, which finds its box in the export. */
export const CELL_COLOR = 'E0C0C0';

const spacingXml = (tag: string, spacing: Spacing): string =>
  `<a:${tag}>${
    'pct' in spacing
      ? `<a:spcPct val="${String(spacing.pct * 1000)}"/>`
      : `<a:spcPts val="${String(spacing.pts * 100)}"/>`
  }</a:${tag}>`;

const paraXml = ({ face, size, spacing }: Probe, text: string, more = ''): string =>
  `<a:p><a:pPr>${spacingXml('lnSpc', spacing)}${more}</a:pPr><a:r><a:rPr lang="en-US" sz="${String(size * 100)}">` +
  `<a:latin typeface="${face}"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`;

const textBox = (
  id: number,
  name: string,
  left: number,
  anchor: string,
  paras: string,
  body = '',
): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${String(id)}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${emu(left)}" y="${emu(TOP)}"/><a:ext cx="${emu(WIDTH)}" cy="${emu(HEIGHT)}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody>` +
  `<a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" anchor="${anchor}"${body}><a:noAutofit/></a:bodyPr>` +
  `<a:lstStyle/>${paras}</p:txBody></p:sp>`;

/** One slide: A and B from the top, C and D up from the bottom, E and F in a cell. */
export function slideShapes(probe: Probe): readonly string[] {
  const two = (first: string, second: string): string =>
    paraXml(probe, first) + paraXml(probe, second);
  return [
    textBox(2, 'top', LEFTS[0], 't', two('A', 'B')),
    textBox(3, 'bottom', LEFTS[1], 'b', two('C', 'D')),
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="cell"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>` +
      `<p:xfrm><a:off x="${emu(LEFTS[2])}" y="${emu(TOP)}"/><a:ext cx="${emu(WIDTH)}" cy="${emu(10)}"/></p:xfrm>` +
      `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/>` +
      `<a:tblGrid><a:gridCol w="${emu(WIDTH)}"/></a:tblGrid><a:tr h="${emu(10)}"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>` +
      `${two('E', 'F')}</a:txBody><a:tcPr marL="0" marR="0" marT="0" marB="0"><a:solidFill><a:srgbClr val="${CELL_COLOR}"/>` +
      `</a:solidFill></a:tcPr></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`,
  ];
}

/** One slide of the outer deck: A over B. */
export function outerShape({ kept, anchor, before, after, pct }: OuterProbe): string {
  const probe: Probe = { face: OUTER_FACE, size: OUTER_SIZE, spacing: { pct } };
  const more = spacingXml('spcBef', { pts: before }) + spacingXml('spcAft', { pts: after });
  const flag = ` spcFirstLastPara="${kept ? '1' : '0'}"`;
  return textBox(
    2,
    'outer',
    LEFTS[0],
    anchor,
    paraXml(probe, 'A', more) + paraXml(probe, 'B', more),
    flag,
  );
}

/** A stack's paragraphs as markup, with nothing stated but what the probe is about. */
export function stackXml({ paras }: StackProbe): string {
  const props = (tag: string, size: number): string =>
    `<a:${tag} lang="en-US" sz="${String(size * 100)}"/>`;
  const markers = {
    bullet: '<a:buFont typeface="Arial"/><a:buChar char="•"/>',
    number: '<a:buFont typeface="Arial"/><a:buAutoNum type="arabicPeriod"/>',
  };
  return paras
    .map(({ items, end, before, after, marker }) => {
      const inner =
        (before === undefined ? '' : spacingXml('spcBef', before)) +
        (after === undefined ? '' : spacingXml('spcAft', after)) +
        (marker === undefined ? '' : markers[marker]);
      const hang = marker === undefined ? '' : ' marL="342900" indent="-342900"';
      const pPr = inner === '' ? '' : `<a:pPr${hang}>${inner}</a:pPr>`;
      const content = items
        .map((item) =>
          'br' in item
            ? `<a:br>${item.br === null ? '' : props('rPr', item.br)}</a:br>`
            : `<a:r>${props('rPr', item[1])}<a:t>${item[0]}</a:t></a:r>`,
        )
        .join('');
      return `<a:p>${pPr}${content}${end === undefined ? '' : props('endParaRPr', end)}</a:p>`;
    })
    .join('');
}

export const stackShape = (probe: StackProbe): string =>
  textBox(2, 'stack', LEFTS[0], 't', stackXml(probe));

/** A justified paragraph of two lines, a break between them. */
export interface JustifiedProbe {
  readonly align: 'just' | 'justLow' | 'dist';
}
export const JUSTIFIED: readonly JustifiedProbe[] = [
  { align: 'just' },
  { align: 'justLow' },
  { align: 'dist' },
];

/** Which of the two lines reach the right edge: the one the break ends, then the last. */
export type Justified = (probe: JustifiedProbe) => readonly [boolean, boolean];

export const justified: Justified = ({ align }) => [true, align === 'dist'];

export const JUSTIFIED_RIVALS: Readonly<Record<string, Justified>> = {
  'a break ends a line as a paragraph does': ({ align }) => [align === 'dist', align === 'dist'],
  'every line': () => [true, true],
};
/** The right edge the lines may reach, in points on the slide. */
export const RIGHT = LEFTS[0] + WIDTH;

export function justifiedShape({ align }: JustifiedProbe): string {
  const run = (text: string): string =>
    `<a:r><a:rPr lang="en-US" sz="2000"/><a:t>${text}</a:t></a:r>`;
  const paras = `<a:p><a:pPr algn="${align}"/>${run('aa bb cc')}<a:br><a:rPr lang="en-US" sz="2000"/></a:br>${run('dd ee ff')}</a:p>`;
  return textBox(2, 'justified', LEFTS[0], 't', paras);
}

/* -------------------------------------------------------------------------- */
/* whole bodies                                                               */
/* -------------------------------------------------------------------------- */

export type BodyQuestion =
  'width' | 'travel' | 'right' | 'shared' | 'turned' | 'column' | 'mirrored';

export interface BodyRun {
  readonly text: string;
  readonly face: string;
  readonly size: number;
  /** `@baseline`, in thousandths of a percent. */
  readonly shift?: number;
  readonly smallCaps?: boolean;
}

/** A break or a paragraph mark, which draws nothing. */
export interface BodyMark {
  readonly face: string;
  readonly size: number;
  /** `@baseline`, in thousandths of a percent. */
  readonly shift?: number;
}

export interface BodyPara {
  /** The paragraph's lines before any wrapping, and the break that ends each but the last. */
  readonly rows: readonly { readonly runs: readonly BodyRun[]; readonly br?: BodyMark }[];
  /** `a:endParaRPr`; absent, the mark is the last run or break. */
  readonly mark?: BodyMark;
  readonly pct?: number;
  readonly before?: number;
  readonly after?: number;
  readonly marL?: number;
  readonly indent?: number;
  readonly marR?: number;
  readonly align?: 'ctr' | 'r';
  readonly marker?: 'bullet' | 'number' | BodyMarker;
}

/** A bullet in a face and at a size of its own. */
export interface BodyMarker {
  readonly char: string;
  readonly face: string;
  /** `a:buSzPct`, of the size of the text beside it. */
  readonly percent: number;
}

export interface BodyProbe {
  readonly id: string;
  readonly asks: BodyQuestion;
  readonly paras: readonly BodyPara[];
  readonly width: number;
  readonly vert?: 'eaVert' | 'mongolianVert' | 'wordArtVert' | 'wordArtVertRtl';
  /** `@spcFirstLastPara`. */
  readonly kept?: boolean;
}

const WORDS = 'aaaa bbbb cccc dddd';
/** Courier New at this size advances 12 points a character. */
const FIXED: BodyMark = { face: 'Courier New', size: 20 };
const [LATIN, DEEP, SHALLOW, KANJI] = ['Arial', 'MV Boli', 'Comic Sans MS', 'MS Gothic'] as const;

const line = (...runs: BodyRun[]): BodyPara => ({ rows: [{ runs }] });
const text = (face: string, size = 40, more: Partial<BodyRun> = {}, letters = 'ab'): BodyRun => ({
  text: letters,
  face,
  size,
  ...more,
});
const opening = (
  id: string,
  asks: BodyQuestion,
  width: number,
  more: Partial<BodyPara>,
  words = WORDS,
): BodyProbe => ({
  id,
  asks,
  width,
  paras: [{ ...line({ ...FIXED, text: words }), ...more }],
});
const HUNG = { marL: 18, indent: -18 };

/** Two of one paragraph: the first line's baseline and the last line's height hold the answer. */
const shared = (id: string, para: BodyPara, pct = 200): BodyProbe => ({
  id: `${id}@${String(pct)}`,
  asks: 'shared',
  width: 600,
  paras: [
    { ...para, pct },
    { ...para, pct },
  ],
});

const SPACED = ['before', 'after'] as const;

/** A first line far enough in to hold any marker beside it. */
const beside = (face: string, percent: number, char = '•'): Partial<BodyPara> => ({
  marL: 108,
  indent: -108,
  marker: { char, face, percent },
});

export const BODIES: readonly BodyProbe[] = [
  ...[133, 145, 157, 170].flatMap((width) => [
    opening(`indent-${String(width)}`, 'width', width, { indent: 36 }),
    opening(`hung-${String(width)}`, 'width', width, { marL: 36, indent: -36 }),
    opening(`bullet-${String(width)}`, 'width', width, { ...HUNG, marker: 'bullet' }),
    opening(`number-${String(width)}`, 'width', width, { ...HUNG, marker: 'number' }),
  ]),
  ...([undefined, 'ctr', 'r'] as const).flatMap((algn) => {
    const align = algn === undefined ? {} : { align: algn };
    const named = algn ?? 'l';
    return [
      opening(
        `bullet-${named}`,
        'travel',
        300,
        { marL: 36, indent: -18, marker: 'bullet', ...align },
        'aaaa bb',
      ),
      opening(`number-${named}`, 'travel', 300, { ...HUNG, marker: 'number', ...align }, 'aaaa bb'),
      opening(`right-${named}`, 'right', 300, { marR: 60, ...align }, `${WORDS} eeee ffff`),
      opening(`right-hung-${named}`, 'right', 300, { marL: 36, marR: 60, ...align }),
    ];
  }),
  ...[90, 100, 200].flatMap((pct) => [
    shared('arial-courier', line(text(LATIN), text('Courier New', 40, {}, 'cd')), pct),
    shared('courier-arial', line(text('Courier New'), text(LATIN, 40, {}, 'cd')), pct),
    shared('arial-deep', line(text(LATIN), text(DEEP, 40, {}, 'cd')), pct),
  ]),
  ...[38, 36, 30, 24].map((size) =>
    shared(`arial-deep-${String(size)}`, line(text(LATIN), text(DEEP, size, {}, 'cd'))),
  ),
  ...[38, 30].map((size) =>
    shared(`gothic-arial-${String(size)}`, line(text(KANJI), text(LATIN, size, {}, 'cd'))),
  ),
  ...[30000, -25000].map((shift) =>
    shared(`deep-shifted-${String(shift)}`, line(text(LATIN), text(DEEP, 40, { shift }, 'cd'))),
  ),
  shared('deep-small-caps', {
    ...line(text(DEEP, 40, { smallCaps: true })),
    mark: { face: LATIN, size: 40 },
  }),
  ...[10, 40, 80].map((size) =>
    shared(`mark-deep-${String(size)}`, { ...line(text(LATIN)), mark: { face: DEEP, size } }),
  ),
  ...[30, 20].map((size) =>
    shared(`mark-after-${String(size)}`, {
      ...line(text(LATIN), text(LATIN, size, {}, 'cd')),
      mark: { face: DEEP, size: 40 },
    }),
  ),
  shared('mark-after-shift', {
    ...line(text(LATIN), text(LATIN, 36, { shift: 30000 }, 'cd')),
    mark: { face: DEEP, size: 40 },
  }),
  shared('mark-after-small-caps', {
    ...line(text(LATIN), text(LATIN, 36, { smallCaps: true }, 'cd')),
    mark: { face: DEEP, size: 40 },
  }),
  shared('mark-shifted', { ...line(text(LATIN)), mark: { face: DEEP, size: 40, shift: 30000 } }),
  shared('mark-of-small-caps', line(text(LATIN), text(DEEP, 40, { smallCaps: true }, 'cd'))),
  shared('mark-unstated', line(text(LATIN), text(DEEP, 10, {}, 'cd'))),
  shared('mark-gothic', { ...line(text(LATIN)), mark: { face: KANJI, size: 40 } }),
  shared('mark-shallow', { ...line(text(LATIN)), mark: { face: SHALLOW, size: 40 } }),
  ...[10, 80].map((size) =>
    shared(`break-deep-${String(size)}`, {
      rows: [
        { runs: [text(LATIN)], br: { face: DEEP, size } },
        { runs: [text(LATIN, 40, {}, 'cd')] },
      ],
    }),
  ),
  shared('empty-gothic', { rows: [{ runs: [] }], mark: { face: KANJI, size: 40 } }),
  ...[100, 200].flatMap((pct): BodyProbe[] => {
    const para = { ...line({ ...FIXED, text: WORDS }), mark: { face: DEEP, size: 20 }, pct };
    return [
      { id: `mark-wrapped@${String(pct)}`, asks: 'shared', width: 133, paras: [para, para] },
      ...[50, 200].map((percent) =>
        shared(
          `marker-deep-${String(percent)}`,
          { ...line(text(LATIN)), ...beside(DEEP, percent) },
          pct,
        ),
      ),
    ];
  }),
  ...(['eaVert', 'mongolianVert'] as const).flatMap((vert) =>
    [80, 90, 100, 120, 150, 190, 210, 250].map((pct): BodyProbe => ({
      id: `${vert}-${String(pct)}`,
      asks: 'turned',
      width: 300,
      vert,
      paras: [
        { ...line(text(LATIN), text(LATIN, 20, {}, 'cd')), pct },
        { ...line(text(KANJI, 40, {}, '日')), pct },
      ],
    })),
  ),
  ...(['eaVert', 'mongolianVert'] as const).flatMap((vert) =>
    (
      [
        ['half', LATIN, 50, '•'],
        ['double', LATIN, 200, '•'],
        ['deep', DEEP, 50, '•'],
        ['kanji', KANJI, 100, '中'],
        ['kanji-half', KANJI, 50, '・'],
      ] as const
    ).map(([name, face, percent, char]): BodyProbe => ({
      id: `${vert}-marker-${name}`,
      asks: 'turned',
      width: 300,
      vert,
      paras: [{ ...line(text(LATIN)), ...beside(face, percent, char) }],
    })),
  ),
  ...(['wordArtVert', 'wordArtVertRtl'] as const).flatMap((vert) => [
    ...[50, 90, 100, 150, 250].map((pct): BodyProbe => {
      const para = { ...line(text(LATIN, 20, {}, 'A')), pct };
      return {
        id: `${vert}-${String(pct)}`,
        asks: 'column',
        width: 300,
        vert,
        paras: [para, para, para],
      };
    }),
    {
      id: `${vert}-empty`,
      asks: 'column' as const,
      width: 300,
      vert,
      paras: [
        line(text(LATIN, 20, {}, 'A')),
        { rows: [{ runs: [] }], mark: { face: LATIN, size: 40 } },
        line(text(LATIN, 20, {}, 'A')),
      ],
    },
  ]),
  ...(['mongolianVert', 'wordArtVert', 'eaVert', 'wordArtVertRtl'] as const).flatMap((vert) =>
    [false, true].flatMap((kept) =>
      SPACED.map((side): BodyProbe => ({
        id: `${vert}-${side}${kept ? '-kept' : ''}`,
        asks: 'mirrored',
        width: 300,
        vert,
        kept,
        paras: [10, 20, 40].map((space) => ({
          ...line(text(LATIN, 20, {}, 'A')),
          [side]: space,
        })),
      })),
    ),
  ),
];

/** One answer to each question about a body; `BODY_RIVALS` lists the others. */
export interface BodyRules {
  /** What a paragraph's first line is wrapped in. */
  readonly width: 'the column past its start' | 'the column past marL' | 'the whole column';
  /** Where a marker goes when its line is centred or set right. */
  readonly travel: 'with its line' | 'nowhere';
  /** What `@marR` does. */
  readonly right: 'narrows the column' | 'nothing';
  /** Whose box divides a line of several faces; the mark's is at the size the run before it asks. */
  readonly shared:
    | 'every run at its drawn size, and the mark'
    | 'every run at its drawn size'
    | 'every run at its asked size, and the mark'
    | 'every run at its drawn size, and the mark at its own'
    | "every run at its drawn size, and the mark at the line's"
    | "every run at its drawn size, and the mark at that run's drawn size"
    | 'every run at its drawn size, and the mark unshifted'
    | 'every run at its drawn size, and the mark on every line'
    | 'every run at its drawn size, and the mark and the marker'
    | 'the largest run'
    | 'the boxes unscaled';
  /** Where glyphs sit across a line of an East Asian column, a marker's among them. */
  readonly turned:
    | 'centred on half a line'
    | 'centred on half a line, a marker on the baseline beside it'
    | 'centred on half the advance'
    | "on the face's baseline";
  /** How wide a stacked column is. */
  readonly column: 'its cell at the line spacing' | 'its cell' | 'its cell, or nothing if empty';
  /** Which side a paragraph's space is on where lines stack from the left. */
  readonly mirrored: 'after first, before last' | 'before first, after last';
}

export const BODY_WINNERS: BodyRules = {
  width: 'the column past its start',
  travel: 'with its line',
  right: 'narrows the column',
  shared: 'every run at its drawn size, and the mark',
  turned: 'centred on half a line',
  column: 'its cell at the line spacing',
  mirrored: 'after first, before last',
};

export const BODY_RIVALS: { readonly [Q in BodyQuestion]: readonly BodyRules[Q][] } = {
  width: ['the column past marL', 'the whole column'],
  travel: ['nowhere'],
  right: ['nothing'],
  shared: [
    'every run at its drawn size',
    'every run at its asked size, and the mark',
    'every run at its drawn size, and the mark at its own',
    "every run at its drawn size, and the mark at the line's",
    "every run at its drawn size, and the mark at that run's drawn size",
    'every run at its drawn size, and the mark unshifted',
    'every run at its drawn size, and the mark on every line',
    'every run at its drawn size, and the mark and the marker',
    'the largest run',
    'the boxes unscaled',
  ],
  turned: [
    'centred on half a line, a marker on the baseline beside it',
    'centred on half the advance',
    "on the face's baseline",
  ],
  column: ['its cell', 'its cell, or nothing if empty'],
  mirrored: ['before first, after last'],
};

/** One drawn string: where it starts along its line, if known, and its baseline across. */
export type Drawn = readonly [text: string, along: number | null, across: number];

/** The size a run's glyphs are drawn at. */
const drawnSize = ({ size, shift, smallCaps }: BodyRun): number =>
  size * (shift === undefined ? 1 : 2 / 3) * (smallCaps === true ? 0.8 : 1);

/** The size a line's closing mark counts at, under each reading. */
function markSize(runs: readonly BodyRun[], mark: BodyMark, rule: BodyRules['shared']): number {
  const before = runs.at(-1);
  const drawn = mark.shift === undefined ? 1 : 2 / 3;
  switch (rule) {
    case 'every run at its drawn size, and the mark at its own':
      return mark.size * drawn;
    case "every run at its drawn size, and the mark at the line's":
      return Math.max(...runs.map((run) => run.size)) * drawn;
    case "every run at its drawn size, and the mark at that run's drawn size":
      return before === undefined ? 0 : drawnSize(before);
    case 'every run at its drawn size, and the mark unshifted':
      return before?.size ?? 0;
    default:
      return (before?.size ?? 0) * drawn;
  }
}

/** Seven sixths of the font's box, the cell of a stacked glyph (T6). */
const CELL = 7 / 6;
/** The advance of Arial's A, in ems, which centres it in its column. */
const LETTER_A = 1366 / 2048;
/** The advance of the marker, in ems of Arial for the bullet and of Courier New for the number. */
const MARKERS = {
  bullet: { text: '•', em: 717 / 2048 },
  number: { text: '1000.', em: 5 * 0.6 },
} as const;

/** The words of a line that fit a width, twelve points a character, and what is left. */
function fit(words: string, width: number): [string, string] {
  const all = words.split(' ');
  let n = 1;
  while (n < all.length && all.slice(0, n + 1).join(' ').length * 12 <= width) n += 1;
  return [all.slice(0, n).join(' '), all.slice(n).join(' ')];
}

/** Where a body draws its strings under a set of rules, and its height where PowerPoint says. */
export function bodyOf(
  { paras, width, vert, kept = false }: BodyProbe,
  rules: BodyRules,
  boxes: Readonly<Record<string, Box>>,
): { drawn: Drawn[]; height: number | null } {
  const boxOf = (face: string): Box => boxes[face] as Box;
  const share = (face: string): number => {
    const { ascent, descent } = boxOf(face);
    return descent / (ascent + descent);
  };
  const stacked = vert === 'wordArtVert' || vert === 'wordArtVertRtl';
  const turned = vert === 'eaVert' || vert === 'mongolianVert';
  const mirrored = vert === 'mongolianVert' || vert === 'wordArtVert';

  interface Line {
    readonly runs: readonly BodyRun[];
    readonly mark?: BodyMark | undefined;
    readonly along: number;
    readonly marker?: (BodyRun & { readonly along: number }) | undefined;
    readonly pct: number;
  }
  const drawn: Drawn[] = [];
  let at = 0;
  paras.forEach((para, index) => {
    const { marL = 0, indent = 0, pct = 100, before = 0, after = 0 } = para;
    const column = width - (rules.right === 'nothing' ? 0 : (para.marR ?? 0));
    const lines: Line[] = [];
    para.rows.forEach(({ runs, br }, row) => {
      const mark = br ?? (row === para.rows.length - 1 ? (para.mark ?? runs.at(-1)) : undefined);
      const [only] = runs;
      if (typeof para.marker === 'object') {
        const { char, face, percent } = para.marker;
        const size = ((only?.size ?? 0) * percent) / 100;
        const marker = { text: char, face, size, along: marL + indent };
        lines.push({ runs, mark, along: marL, pct, ...(row === 0 ? { marker } : {}) });
        return;
      }
      if (only?.face !== FIXED.face || runs.length > 1) {
        lines.push({ runs, mark, along: marL + indent, pct });
        return;
      }
      const marker = para.marker === undefined ? undefined : MARKERS[para.marker];
      const markerAt = Math.max(0, marL + Math.min(0, indent));
      const start =
        marker === undefined
          ? marL + indent
          : Math.max(marL, -indent, markerAt + marker.em * only.size);
      let rest = only.text;
      for (let n = 0; rest !== ''; n += 1) {
        const left = n === 0 ? start : marL;
        const past = { 'the column past marL': marL, 'the whole column': 0 }[rules.width as string];
        const [words, more] = fit(rest, column - (n === 0 ? (past ?? left) : left));
        rest = more;
        const spare = column - left - words.length * 12;
        const offset = { ctr: spare / 2, r: spare, l: 0 }[para.align ?? 'l'];
        const marked =
          rest === '' || rules.shared === 'every run at its drawn size, and the mark on every line';
        lines.push({
          runs: [{ ...only, text: words }],
          ...(marked ? { mark } : {}),
          along: left + offset,
          pct,
          ...(n === 0 && marker !== undefined
            ? {
                marker: {
                  text: marker.text,
                  face: LATIN,
                  size: only.size,
                  along: markerAt + (rules.travel === 'nowhere' ? 0 : offset),
                },
              }
            : {}),
        });
      }
    });

    const swap = mirrored && rules.mirrored === 'after first, before last';
    const paid = {
      before: index > 0 || kept ? before : 0,
      after: index < paras.length - 1 || kept ? after : 0,
    };
    at += swap ? paid.after : paid.before;
    lines.forEach(({ runs, mark, along, marker, pct: percent }, n) => {
      const last = index === paras.length - 1 && n === lines.length - 1 && !kept;
      const asked = Math.max(
        ...runs.map((run) => run.size),
        runs.length === 0 ? (mark?.size ?? 0) : 0,
      );
      const largest = runs.find((run) => run.size === asked);
      const face = largest?.face ?? mark?.face ?? LATIN;
      const cell = CELL * (boxOf(face).ascent + boxOf(face).descent) * asked;
      const natural = stacked ? cell : NATURAL * asked;
      const empty = runs.length === 0;
      const advance = stacked
        ? {
            'its cell at the line spacing': (percent / 100) * cell,
            'its cell': cell,
            'its cell, or nothing if empty': empty ? 0 : (percent / 100) * cell,
          }[rules.column]
        : (percent / 100) * natural;

      const counted = [
        ...runs.map((run) => ({
          face: run.face,
          size:
            rules.shared === 'every run at its asked size, and the mark'
              ? run.size
              : drawnSize(run),
        })),
        ...(empty ? [{ face, size: asked }] : []),
        ...(mark === undefined || empty || rules.shared === 'every run at its drawn size'
          ? []
          : [{ face: mark.face, size: markSize(runs, mark, rules.shared) }]),
        ...(marker !== undefined &&
        rules.shared === 'every run at its drawn size, and the mark and the marker'
          ? [marker]
          : []),
      ];
      const parts = rules.shared === 'the largest run' ? [{ face, size: asked }] : counted;
      const raw = rules.shared === 'the boxes unscaled';
      const down = Math.max(
        ...parts.map(({ face: one, size }) => (raw ? boxOf(one).descent : share(one)) * size),
      );
      const up = Math.max(
        ...parts.map(({ face: one, size }) => (raw ? boxOf(one).ascent : 1 - share(one)) * size),
      );
      const halved = stacked || (turned && rules.turned !== "on the face's baseline");
      const descent = halved ? natural / 2 : (natural * down) / (up + down);
      // The rule of `lastLine`, over this line's own natural height.
      const height =
        natural *
        NATURAL ** -1 *
        lastLine((advance / natural) * NATURAL, (descent / natural) * NATURAL);
      const drop =
        turned && rules.turned === 'centred on half the advance' ? advance / 2 : height - descent;
      const box = last ? height : advance;
      const offsetOf = ({ face: one, size }: BodyMark): number => {
        const { ascent, descent: below } = boxOf(one);
        if (stacked) return (LETTER_A * size) / 2;
        return halved ? ((ascent - below) / 2) * size : 0;
      };
      const acrossOf = (from: number): number => at + (mirrored ? box - from : from);
      if (marker !== undefined) {
        const beside =
          rules.turned === 'centred on half a line, a marker on the baseline beside it';
        const offset = offsetOf(beside ? (runs[0] ?? marker) : marker);
        drawn.push([marker.text, marker.along, acrossOf(drop + offset)]);
      }
      runs.forEach((run, k) => {
        const raised = ((run.shift ?? 0) / 100000) * run.size;
        drawn.push([
          run.smallCaps === true ? run.text.toUpperCase() : run.text,
          k === 0 && !stacked ? along : null,
          acrossOf(drop + offsetOf(run) - raised),
        ]);
      });
      at += box;
    });
    at += swap ? paid.before : paid.after;
  });
  return { drawn, height: vert === undefined ? at : null };
}

const markXml = (tag: string, { face, size, shift }: BodyMark, more = ''): string =>
  `<a:${tag} lang="en-US" sz="${String(size * 100)}"${shift === undefined ? '' : ` baseline="${String(shift)}"`}${more}><a:latin typeface="${face}"/><a:ea typeface="${face}"/></a:${tag}>`;

function markerXml(marker: BodyPara['marker']): string {
  if (marker === undefined) return '';
  if (marker === 'number')
    return '<a:buFont typeface="Arial"/><a:buAutoNum type="arabicPeriod" startAt="1000"/>';
  const { char, face, percent } =
    marker === 'bullet' ? { char: '•', face: 'Arial', percent: undefined } : marker;
  const size = percent === undefined ? '' : `<a:buSzPct val="${String(percent * 1000)}"/>`;
  return `${size}<a:buFont typeface="${face}"/><a:buChar char="${char}"/>`;
}

/** A body's paragraphs as markup. */
export function bodyXml({ paras }: BodyProbe): string {
  return paras
    .map((para) => {
      const attrs = [
        ...(['marL', 'marR', 'indent'] as const).map((name) =>
          para[name] === undefined ? '' : ` ${name}="${emu(para[name])}"`,
        ),
        para.align === undefined ? '' : ` algn="${para.align}"`,
      ].join('');
      const kids =
        (para.pct === undefined ? '' : spacingXml('lnSpc', { pct: para.pct })) +
        (para.before === undefined ? '' : spacingXml('spcBef', { pts: para.before })) +
        (para.after === undefined ? '' : spacingXml('spcAft', { pts: para.after })) +
        markerXml(para.marker);
      const rows = para.rows
        .map(
          ({ runs, br: ends }) =>
            runs
              .map((run) => {
                const more = run.smallCaps === true ? ' cap="small"' : '';
                return `<a:r>${markXml('rPr', run, more)}<a:t>${run.text}</a:t></a:r>`;
              })
              .join('') + (ends === undefined ? '' : `<a:br>${markXml('rPr', ends)}</a:br>`),
        )
        .join('');
      const end = para.mark === undefined ? '' : markXml('endParaRPr', para.mark);
      return `<a:p><a:pPr${attrs}>${kids}</a:pPr>${rows}${end}</a:p>`;
    })
    .join('');
}

/** The attributes of a body besides its zero insets. */
export const bodyAttrs = ({ vert, kept }: BodyProbe): string =>
  (vert === undefined ? '' : ` vert="${vert}"`) + (kept === true ? ' spcFirstLastPara="1"' : '');

export const bodyShape = (probe: BodyProbe): string =>
  textBox(2, 'body', LEFTS[0], 't', bodyXml(probe), bodyAttrs(probe)).replace(
    `cx="${emu(WIDTH)}"`,
    `cx="${emu(probe.width)}"`,
  );

/** A drawn origin on the slide, in points, as a distance along its line and across the stack. */
export function placed(
  { vert, width }: BodyProbe,
  x: number,
  y: number,
): readonly [along: number, across: number] {
  if (vert === undefined) return [x - LEFTS[0], y - TOP];
  const mirrored = vert === 'mongolianVert' || vert === 'wordArtVert';
  return [y - TOP, mirrored ? x - LEFTS[0] : LEFTS[0] + width - x];
}
