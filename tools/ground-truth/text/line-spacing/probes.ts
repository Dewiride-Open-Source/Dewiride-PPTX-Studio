/**
 * Experiment T15 - how tall a spaced block's last line is, and where every line's baseline sits.
 *
 * Each of `PROBES` is one face at one `a:lnSpc`: two lines in a text box anchored to the top, in
 * one anchored to the bottom, and in a table cell. `OUTER`, `STACKS` and `BODIES` ask what else
 * moves a line, and what is painted on it. `models.ts` holds the readings.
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
  'Snap ITC',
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
  stack(
    'bare-after-nothing',
    'unstated',
    {
      items: [
        ['A', 40],
        ['', 10],
      ],
    },
    { items: [] },
  ),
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
  stack('bullet-nothing', 'marker', marked('bullet', [['', 20]], 20), Z),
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
  attrs = '',
  width = WIDTH,
): string =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${String(id)}" name="${name}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
  `<p:spPr><a:xfrm><a:off x="${emu(left)}" y="${emu(TOP)}"/><a:ext cx="${emu(width)}" cy="${emu(HEIGHT)}"/></a:xfrm>` +
  `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr><p:txBody>` +
  `<a:bodyPr${attrs.includes(' wrap=') ? '' : ' wrap="square"'} lIns="0" tIns="0" rIns="0" bIns="0" anchor="${anchor}"${attrs}>` +
  `<a:noAutofit/></a:bodyPr>` +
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

/* -------------------------------------------------------------------------- */
/* whole bodies                                                               */
/* -------------------------------------------------------------------------- */

export type BodyQuestion =
  | 'width'
  | 'travel'
  | 'right'
  | 'sized'
  | 'shared'
  | 'turned'
  | 'column'
  | 'stacked'
  | 'mirrored'
  | 'tagged'
  | 'aligned'
  | 'centred'
  | 'hyphened'
  | 'stretched'
  | 'shaped'
  | 'ruled'
  | 'lit'
  | 'columnRuled'
  | 'columnLit';

/** What a run says it is written in; either attribute may be left out. */
export interface Tag {
  readonly lang?: string;
  readonly altLang?: string;
}

/** A break or a paragraph mark, which draws nothing. */
export interface BodyMark {
  readonly face: string;
  readonly size: number;
  /** `@baseline`, in thousandths of a percent. */
  readonly shift?: number;
}

export interface BodyRun extends BodyMark {
  readonly text: string;
  /** English where absent. */
  readonly tag?: Tag;
  readonly smallCaps?: boolean;
  /** `@u`. */
  readonly underline?: 'sng' | 'words' | 'heavy' | 'dbl';
  readonly struck?: true;
  /** Its colour, black where absent, and its highlight's. */
  readonly color?: string;
  readonly lit?: string;
}

export interface BodyPara {
  /** The paragraph's lines before any wrapping, and the break that ends each but the last. */
  readonly rows: readonly { readonly runs: readonly BodyRun[]; readonly br?: BodyMark }[];
  /** `a:endParaRPr`; absent, the mark is the last run or break. */
  readonly mark?: BodyMark;
  readonly pct?: number;
  readonly before?: Spacing;
  readonly after?: Spacing;
  readonly marL?: number;
  readonly indent?: number;
  readonly marR?: number;
  readonly align?: 'ctr' | 'r' | 'just' | 'justLow' | 'thaiDist' | 'dist';
  readonly marker?: 'bullet' | 'number' | BodyMarker;
  /** What its `a:defRPr` says every run in it is written in. */
  readonly inherits?: Tag;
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
  /** `@anchorCtr`, and `@wrap="none"`. */
  readonly centred?: boolean;
  readonly unwrapped?: boolean;
}

const [LATIN, DEEP, SHALLOW, KANJI, FIXED, LOW_RULED] = [
  'Arial',
  'MV Boli',
  'Comic Sans MS',
  'MS Gothic',
  'Courier New',
  'Snap ITC',
] as const;
const WORDS = 'aaaa bbbb cccc dddd';
const SUP = { shift: 30000 } as const;
const SUB = { shift: -25000 } as const;
const CAPS = { smallCaps: true } as const;

const text = (face: string, size = 40, more: Partial<BodyRun> = {}, letters = 'ab'): BodyRun => ({
  text: letters,
  face,
  size,
  ...more,
});
/** Courier New, which advances twelve points a character at this size. */
const fixed = (letters: string, more: Partial<BodyRun> = {}, size = 20): BodyRun =>
  text(FIXED, size, more, letters);
const line = (...runs: BodyRun[]): BodyPara => ({ rows: [{ runs }] });
const body = (
  asks: BodyQuestion,
  id: string,
  paras: BodyPara | readonly BodyPara[],
  more: Partial<BodyProbe> = {},
): BodyProbe => ({
  id,
  asks,
  width: 600,
  paras: 'rows' in paras ? [paras] : paras,
  ...more,
});
/** Two of one paragraph: the first line's baseline and the last line's height hold the answer. */
const twice = (
  asks: BodyQuestion,
  id: string,
  para: BodyPara,
  pct = 200,
  more: Partial<BodyProbe> = {},
): BodyProbe => {
  const spaced = { ...para, pct };
  return body(asks, `${id}@${String(pct)}`, [spaced, spaced], more);
};

/** Where a first line starts, and what it is wrapped in. */
const openings = (): readonly BodyProbe[] => {
  const opening = (
    asks: BodyQuestion,
    id: string,
    width: number,
    more: Partial<BodyPara>,
    words = WORDS,
  ): BodyProbe => body(asks, id, { ...line(fixed(words)), ...more }, { width });
  const hung = { marL: 18, indent: -18 };
  const mark = { face: FIXED, size: 20 };
  const broken = { rows: [{ runs: [fixed(WORDS)], br: mark }, { runs: [fixed(WORDS)] }] };
  return [
    ...[133, 145, 157, 170].flatMap((width) => [
      opening('width', `indent-${String(width)}`, width, { indent: 36 }),
      opening('width', `hung-${String(width)}`, width, { marL: 36, indent: -36 }),
      opening('width', `bullet-${String(width)}`, width, { ...hung, marker: 'bullet' }),
      opening('width', `number-${String(width)}`, width, { ...hung, marker: 'number' }),
    ]),
    body('width', 'indent-break', { ...broken, indent: 36 }, { width: 145 }),
    body('width', 'hung-break', { ...broken, marL: 36, indent: -36 }, { width: 145 }),
    body('width', 'indent-break-wide', { ...broken, indent: 36 }, { width: 170 }),
    body('width', 'hung-break-wide', { ...broken, marL: 36, indent: -36 }, { width: 170 }),
    ...([undefined, 'ctr', 'r'] as const).flatMap((algn) => {
      const align = algn === undefined ? {} : { align: algn };
      const named = algn ?? 'l';
      const inset = { marL: 36, indent: -18, marker: 'bullet', ...align } as const;
      const numbered = { ...hung, marker: 'number', ...align } as const;
      return [
        opening('travel', `bullet-${named}`, 300, inset, 'aaaa bb'),
        opening('travel', `number-${named}`, 300, numbered, 'aaaa bb'),
        opening('right', `right-${named}`, 300, { marR: 60, ...align }, `${WORDS} eeee ffff`),
        opening('right', `right-hung-${named}`, 300, { marL: 36, marR: 60, ...align }),
      ];
    }),
  ];
};

/** What a line's natural height follows. */
const sizes = (): readonly BodyProbe[] => {
  const small = text(LATIN, 20, {}, 'cd');
  const plain = (size: number): BodyMark => ({ face: LATIN, size });
  const single = (id: string, para: BodyPara, width = 600): BodyProbe =>
    twice('sized', id, para, 100, { width });
  return [
    single('sup', line(text(LATIN, 40, SUP))),
    twice('sized', 'sup', line(text(LATIN, 40, SUP)), 190),
    ...[10, 80].map((size) =>
      single(`sup-mark-${String(size)}`, { ...line(text(LATIN, 40, SUP)), mark: plain(size) }),
    ),
    single('sup-beside-20', line(text(LATIN, 40, SUP), small)),
    single('sup-beside-30', line(text(LATIN, 40, SUP), text(LATIN, 30, {}, 'cd'))),
    single('caps', line(text(LATIN, 40, CAPS))),
    single('caps-beside', line(text(LATIN, 40, CAPS), small)),
    single('capital-beside', line(text(LATIN, 40, CAPS, 'aBa'), small)),
    single('caps-sup-beside', line(text(LATIN, 40, { ...CAPS, ...SUP }), small)),
    single('caps-sub-beside', line(text(LATIN, 40, { ...CAPS, ...SUB }), small)),
    single('empty-sup', { rows: [{ runs: [] }], mark: { ...plain(40), ...SUP } }),
    single('break-sup', {
      rows: [{ runs: [], br: { ...plain(40), ...SUP } }, { runs: [text(LATIN, 40)] }],
    }),
    single('caps-break', {
      rows: [{ runs: [text(LATIN, 40, CAPS)], br: plain(10) }, { runs: [small] }],
    }),
    single('caps-wrapped', line(fixed('aaaaaaaaaaaaaaaa', CAPS)), 100),
    single('caps-hanging', line(fixed('aaaaaaaa bbbbbbbb', CAPS)), 100),
    single('caps-hanging-plain', line(fixed('aaaa', CAPS), fixed(' '), fixed('bbbb', CAPS)), 60),
    single(
      'sup-wrapped',
      { ...line(fixed('aaaa bbbb cccc', SUP, 40)), mark: { face: FIXED, size: 40 } },
      200,
    ),
    body('sized', 'sup-space', [
      line(small),
      { ...line(text(LATIN, 40, SUP)), before: FULL, after: { pct: 50 } },
      line(small),
    ]),
  ];
};

/** A first line far enough in to hold any marker beside it. */
const beside = (face: string, percent: number, char = '•'): Partial<BodyPara> => ({
  marL: 108,
  indent: -108,
  marker: { char, face, percent },
});

/** Whose boxes divide a line that several faces share. */
const mixtures = (): readonly BodyProbe[] => {
  const shared = (id: string, para: BodyPara, pct = 200): BodyProbe =>
    twice('shared', id, para, pct);
  const deep = (size: number): BodyMark => ({ face: DEEP, size });
  return [
    ...[90, 100, 200].flatMap((pct) => [
      shared('arial-courier', line(text(LATIN), text(FIXED, 40, {}, 'cd')), pct),
      shared('courier-arial', line(text(FIXED), text(LATIN, 40, {}, 'cd')), pct),
      shared('arial-deep', line(text(LATIN), text(DEEP, 40, {}, 'cd')), pct),
    ]),
    ...[38, 36, 30, 24].map((size) =>
      shared(`arial-deep-${String(size)}`, line(text(LATIN), text(DEEP, size, {}, 'cd'))),
    ),
    ...[38, 30].map((size) =>
      shared(`gothic-arial-${String(size)}`, line(text(KANJI), text(LATIN, size, {}, 'cd'))),
    ),
    ...[SUP, SUB].map(({ shift }) =>
      shared(`deep-shifted-${String(shift)}`, line(text(LATIN), text(DEEP, 40, { shift }, 'cd'))),
    ),
    shared('deep-small-caps', {
      ...line(text(DEEP, 40, CAPS)),
      mark: { face: LATIN, size: 40 },
    }),
    ...[10, 40, 80].map((size) =>
      shared(`mark-deep-${String(size)}`, { ...line(text(LATIN)), mark: deep(size) }),
    ),
    ...[30, 20].map((size) =>
      shared(`mark-after-${String(size)}`, {
        ...line(text(LATIN), text(LATIN, size, {}, 'cd')),
        mark: deep(40),
      }),
    ),
    shared('mark-after-shift', {
      ...line(text(LATIN), text(LATIN, 36, SUP, 'cd')),
      mark: deep(40),
    }),
    shared('mark-after-small-caps', {
      ...line(text(LATIN), text(LATIN, 36, CAPS, 'cd')),
      mark: deep(40),
    }),
    shared('mark-shifted', { ...line(text(LATIN)), mark: { ...deep(40), ...SUP } }),
    shared('mark-of-small-caps', line(text(LATIN), text(DEEP, 40, CAPS, 'cd'))),
    shared('mark-unstated', line(text(LATIN), text(DEEP, 10, {}, 'cd'))),
    shared('mark-gothic', { ...line(text(LATIN)), mark: { face: KANJI, size: 40 } }),
    shared('mark-shallow', { ...line(text(LATIN)), mark: { face: SHALLOW, size: 40 } }),
    ...[10, 80].map((size) =>
      shared(`break-deep-${String(size)}`, {
        rows: [{ runs: [text(LATIN)], br: deep(size) }, { runs: [text(LATIN, 40, {}, 'cd')] }],
      }),
    ),
    shared('empty-gothic', { rows: [{ runs: [] }], mark: { face: KANJI, size: 40 } }),
    ...[100, 200].flatMap((pct) => [
      twice('shared', 'mark-wrapped', { ...line(fixed(WORDS)), mark: deep(20) }, pct, {
        width: 133,
      }),
      ...[50, 200].map((percent) =>
        shared(
          `marker-deep-${String(percent)}`,
          { ...line(text(LATIN)), ...beside(DEEP, percent) },
          pct,
        ),
      ),
    ]),
  ];
};

/** Where glyphs sit across a line of an East Asian column. */
const turnings = (): readonly BodyProbe[] =>
  (['eaVert', 'mongolianVert'] as const).flatMap((vert) => {
    const turned = (id: string, paras: BodyPara | readonly BodyPara[]): BodyProbe =>
      body('turned', `${vert}-${id}`, paras, { width: 300, vert });
    const kanji = (letters: string, more: Partial<BodyRun> = {}): BodyRun =>
      text(KANJI, 40, more, letters);
    const small = text(LATIN, 20, {}, 'cd');
    return [
      ...[80, 90, 100, 120, 150, 190, 210, 250].map((pct) =>
        turned(String(pct), [
          { ...line(text(LATIN), small), pct },
          { ...line(kanji('日')), pct },
        ]),
      ),
      ...(
        [
          ['half', LATIN, 50, '•'],
          ['double', LATIN, 200, '•'],
          ['deep', DEEP, 50, '•'],
          ['kanji', KANJI, 100, '中'],
          ['kanji-half', KANJI, 50, '・'],
        ] as const
      ).map(([name, face, percent, char]) =>
        turned(`marker-${name}`, { ...line(text(LATIN)), ...beside(face, percent, char) }),
      ),
      ...(vert === 'eaVert' ? [100, 120] : [120]).flatMap((pct) =>
        (
          [
            ['sup', line(text(LATIN), text(LATIN, 40, SUP, 'cd'))],
            ['kanji-sup', line(kanji('日'), kanji('本', SUP))],
            ['kanji-sub', line(kanji('日'), kanji('本', SUB))],
            ['sup-alone', line(kanji('日', SUP), text(LATIN, 40, SUP, 'cd'))],
            ['caps', line(text(LATIN, 40, CAPS), small)],
            ['mixed', line(kanji('日ab本c'), text(LATIN, 20, {}, 'd'), kanji('語'))],
          ] as const
        ).map(([name, para]) => turned(`${name}@${String(pct)}`, { ...para, pct })),
      ),
    ];
  });

/** How wide a stacked column is, and where its text breaks. */
const columns = (): readonly BodyProbe[] =>
  (['wordArtVert', 'wordArtVertRtl'] as const).flatMap((vert) => {
    const a = (size = 20, more: Partial<BodyRun> = {}): BodyRun => text(LATIN, size, more, 'A');
    const column = (id: string, paras: readonly BodyPara[]): BodyProbe =>
      body('column', `${vert}-${id}`, paras, { width: 300, vert });
    const words = (id: string, letters: string, more: Partial<BodyPara> = {}): BodyProbe =>
      body(
        'stacked',
        `${vert}-${id}`,
        { ...line(text(LATIN, 20, {}, letters)), ...more },
        { width: 300, vert },
      );
    const three = 'BBBBBBBB EEEEEEEE BBBBBBBB';
    const plain = { face: LATIN, size: 40 };
    return [
      ...[50, 90, 100, 150, 250].map((pct) => {
        const para = { ...line(a()), pct };
        return column(String(pct), [para, para, para]);
      }),
      column('empty', [line(a()), { rows: [{ runs: [] }], mark: plain }, line(a())]),
      column('empty-sup', [
        line(a()),
        { rows: [{ runs: [] }], mark: { ...plain, ...SUP } },
        line(a()),
      ]),
      ...(
        [
          ['sup', line(a(40, SUP), text(LATIN, 20, {}, 'B'))],
          ['sup-mark', { ...line(a(40, SUP)), mark: plain }],
          ['caps', line(text(LATIN, 40, CAPS, 'b'), text(LATIN, 20, {}, 'B'))],
          ['mark-deep', { ...line(a(40)), mark: { face: DEEP, size: 10 } }],
        ] as const
      ).map(([id, para]) => column(id, [para, para, line(a())])),
      words('words', three),
      words('full', 'BBBBBBBBB EEEEEEEEE BBBB'),
      words('long', 'B'.repeat(25)),
      words('hyphen', 'BBBBBBBBBBB-EEEEEEEEEEE'),
      words('indent', three, { marL: 52, indent: 26 }),
      words('hung', three, { marL: 52, indent: -52 }),
      words('ctr', three, { align: 'ctr' }),
      words('r', three, { align: 'r' }),
    ];
  });

/** Which side a paragraph's space is on. */
const sides = (): readonly BodyProbe[] =>
  (['mongolianVert', 'wordArtVert', 'eaVert', 'wordArtVertRtl'] as const).flatMap((vert) =>
    [false, true].flatMap((kept) =>
      (['before', 'after'] as const).map((side) =>
        body(
          'mirrored',
          `${vert}-${side}${kept ? '-kept' : ''}`,
          [10, 20, 40].map((pts) => ({
            ...line(text(LATIN, 20, {}, 'A')),
            [side]: { pts },
          })),
          { width: 300, vert, kept },
        ),
      ),
    ),
  );

const LINE = { underline: 'sng' } as const;
const NBSP = String.fromCharCode(0xa0);
const SOFT_HYPHEN = String.fromCharCode(0xad);
/** U+20BB7, a kanji past the basic plane. */
const ROOF = String.fromCodePoint(0x20bb7);
const ENGLISH: Tag = { lang: 'en-US' };
const JAPANESE: Tag = { lang: 'ja-JP', altLang: 'en-US' };
const THAI: Tag = { lang: 'th-TH' };
/** MS Gothic, which advances twenty points an ideograph at this size and ten a letter. */
const gothic = (letters: string, tag = JAPANESE, more: Partial<BodyRun> = {}, size = 20): BodyRun =>
  text(KANJI, size, { tag, ...more }, letters);

/** Which tags keep a mark from starting a line, hang it past the edge, or spread the characters. */
const tags = (): readonly BodyProbe[] => {
  const tagged = (id: string, runs: readonly BodyRun[], width = 105, just = false): BodyProbe =>
    body(
      'tagged',
      `tagged-${id}`,
      { ...line(...runs), ...(just ? { align: 'just' } : {}) },
      { width },
    );
  const pairs: readonly Tag[] = [
    JAPANESE,
    { lang: 'ja-JP' },
    { lang: 'ja' },
    { altLang: 'ja-JP' },
    { lang: 'en-US', altLang: 'ja-JP' },
    { lang: 'zh-CN', altLang: 'en-US' },
    { lang: 'zh-TW', altLang: 'en-US' },
    { lang: 'en-US', altLang: 'zh-CN' },
    { lang: 'ko-KR', altLang: 'en-US' },
    { lang: 'en-US', altLang: 'ko-KR' },
    { lang: 'fr-FR', altLang: 'en-US' },
    ENGLISH,
    {},
  ];
  const mixed = [
    ['no-start', '日本語日本', 'ー日本'],
    ['hung', '日本語日本', '。日本'],
    ['no-end', '日本語日「', '本語日'],
  ] as const;
  return [
    ...pairs.map((tag) =>
      tagged(
        `${tag.lang ?? 'none'}-${tag.altLang ?? 'none'}`,
        [gothic('日本語日本。日本語日', tag)],
        105,
        true,
      ),
    ),
    ...mixed.flatMap(([id, before, after]) =>
      [ENGLISH, JAPANESE].flatMap((first) =>
        [ENGLISH, JAPANESE].map((second) =>
          tagged(`${id}-${String(first.lang)}-${String(second.lang)}`, [
            gothic(before, first),
            gothic(after, second),
          ]),
        ),
      ),
    ),
    ...[ENGLISH, JAPANESE].flatMap((tag) => [
      tagged(`stop-${String(tag.lang)}`, [fixed('aaaa bbbb.', { tag })], 115),
      tagged(`comma-space-${String(tag.lang)}`, [fixed('aaaa bbbb, cc', { tag })], 115),
    ]),
    tagged('comma-space-kanji', [gothic('日本語日本、 日本')]),
    tagged('space-comma', [gothic('ああ いい 、うう')], 95),
    tagged('space-comma-en', [gothic('ああ いい 、うう', ENGLISH)], 95),
    tagged('bracket-space', [gothic('ああ いい「 うう')], 115),
    tagged('bracket-space-en', [gothic('ああ いい「 うう', ENGLISH)], 115),
    tagged('bracket-space-latin', [gothic('ああ いい「 aaa')], 115),
    tagged('latin-space-comma', [gothic('ああ aaa 、うう')], 85),
    ...(
      [
        ['lang', { lang: 'ja-JP' }, {}],
        ['altLang', { altLang: 'ja-JP' }, {}],
        ['lang-under-its-own', { lang: 'ja-JP' }, ENGLISH],
        ['altLang-beside-its-own', { altLang: 'ja-JP' }, ENGLISH],
      ] as const
    ).map(([id, inherits, own]) =>
      body(
        'tagged',
        `tagged-inherits-${id}`,
        { ...line(gothic('日本語日本。日本語日', own)), align: 'just', inherits },
        { width: 105 },
      ),
    ),
  ];
};

/** Where alignment puts a line that ends in a mark, or is wider than its column. */
const alignments = (): readonly BodyProbe[] => {
  const aligned = (
    id: string,
    align: 'ctr' | 'r',
    run: BodyRun,
    width: number,
    para: Partial<BodyPara> = {},
  ): BodyProbe =>
    body('aligned', `aligned-${align}-${id}`, { ...line(run), align, ...para }, { width });
  const stop = '日本語日本。日本';
  return (['ctr', 'r'] as const).flatMap((align) => [
    aligned('alone', align, gothic('日本。'), 300),
    aligned('alone-en', align, gothic('日本。', ENGLISH), 300),
    aligned('fits', align, gothic(stop), 125),
    ...[101, 105, 119].map((width) =>
      aligned(`hangs-${String(width)}`, align, gothic(stop), width),
    ),
    aligned('hangs-indented', align, gothic(stop), 125, { marL: 20 }),
    aligned('hangs-latin', align, fixed('aaaa bbbb.', { tag: JAPANESE }), 115),
    aligned('wide', align, gothic('日本', ENGLISH, {}, 80), 60),
  ]);
};

/** Where a body narrower or wider than its box is put. */
const blocks = (): readonly BodyProbe[] => {
  type Aligned = readonly [align: NonNullable<BodyPara['align']> | 'l', para: BodyPara];
  const block = (id: string, paras: readonly Aligned[], more: Partial<BodyProbe> = {}): BodyProbe =>
    body(
      'centred',
      `centred-${id}`,
      paras.map(([align, para]) => ({ ...para, ...(align === 'l' ? {} : { align }) })),
      { width: 100, ...more },
    );
  const mark = { face: FIXED, size: 20 };
  const middling = line(fixed('cccc'));
  const small = line(fixed('bb'));
  const two: BodyPara = { rows: [{ runs: [fixed('cccc')], br: mark }, { runs: [fixed('bb')] }] };
  const wide: BodyPara = {
    rows: [{ runs: [fixed('aaaaaaaaa')], br: mark }, { runs: [fixed('bb')] }],
  };
  const spaced = line(fixed('cccc  '));
  const hung = line(gothic('日本語日本。日本'));
  const short = line(gothic('日本'));
  const centred = { centred: true } as const;
  const unwrapped = { unwrapped: true } as const;
  const narrow = { width: 105 } as const;
  return [
    ...(['l', 'ctr', 'r'] as const).flatMap((align) => [
      block(`two-${align}`, [[align, two]], centred),
      block(`wrapped-${align}`, [[align, line(fixed('aa bb cc dd ee'))]], centred),
      block(`hung-${align}`, [[align, hung]], { ...centred, ...narrow }),
      block(`none-${align}`, [[align, two]], { ...centred, ...unwrapped }),
      block(`none-wide-${align}`, [[align, wide]], { ...centred, ...unwrapped }),
      block(`none-wide-${align}-off`, [[align, wide]], unwrapped),
      block(`none-spaced-${align}`, [[align, spaced]], { ...centred, ...unwrapped }),
      block(`none-spaced-${align}-off`, [[align, spaced]], unwrapped),
      block(`spaced-${align}`, [[align, spaced]], centred),
    ]),
    ...(
      [
        ['l', 'ctr'],
        ['l', 'r'],
        ['ctr', 'l'],
        ['ctr', 'r'],
        ['r', 'ctr'],
      ] as const
    ).map(([one, other]) =>
      block(
        `${one}-${other}`,
        [
          [one, middling],
          [other, small],
        ],
        centred,
      ),
    ),
    block('margin-l', [['l', { ...two, marL: 10 }]], centred),
    block('margin-ctr', [['ctr', { ...two, marL: 10 }]], centred),
    block('margin-r', [['r', { ...two, marR: 10 }]], centred),
    block('margin-hung', [['l', { ...two, marL: 20, indent: -20 }]], centred),
    ...(['just', 'dist'] as const).map((align) =>
      block(`none-${align}-off`, [[align, two]], unwrapped),
    ),
    ...(
      [
        ['ctr', hung, 'ctr', short],
        ['ctr', hung, 'l', short],
        ['ctr', hung, 'r', short],
        ['l', short, 'ctr', hung],
        ['r', hung, 'ctr', short],
        ['ctr', { ...hung, marL: 10 }, 'ctr', short],
        ['ctr', hung, 'ctr', { ...short, marL: 10 }],
      ] as const
    ).map(([one, first, other, second], i) =>
      block(
        `off-${one}-${other}-${String(i)}`,
        [
          [one, first],
          [other, second],
        ],
        i === 5 ? { width: 115 } : narrow,
      ),
    ),
  ];
};

/** What a line that breaks at a soft hyphen draws, and what that counts for. */
const hyphens = (): readonly BodyProbe[] => {
  const word = (more: Partial<BodyRun> = {}): BodyRun => fixed(`aa bb${SOFT_HYPHEN}cccc`, more);
  const hyphened = (id: string, para: BodyPara, width = 80): BodyProbe =>
    body('hyphened', `hyphened-${id}`, para, { width });
  return [
    hyphened('left', line(word())),
    ...(['ctr', 'r', 'just'] as const).map((align) => hyphened(align, { ...line(word()), align })),
    hyphened('paid', line(word()), 70),
    hyphened('ruled', line(word(LINE))),
    hyphened('sizes', line(fixed(`aa bb${SOFT_HYPHEN}`), fixed('cccc', {}, 40)), 100),
    hyphened('inside', line(word()), 300),
    hyphened('last', { ...line(fixed(`aa bb${SOFT_HYPHEN}`)), align: 'r' }),
  ];
};

/** Where a justified or a distributed line puts its spare room. */
const stretches = (): readonly BodyProbe[] => {
  const words = 'aa bb cc dd ee ff gg';
  const mark = { face: FIXED, size: 20 };
  const set = (
    id: string,
    align: 'just' | 'justLow' | 'thaiDist' | 'dist',
    para: BodyPara,
    width = 130,
    vert?: BodyProbe['vert'],
  ): BodyProbe =>
    body(
      'stretched',
      `stretched-${id}`,
      { ...para, align },
      { width, ...(vert === undefined ? {} : { vert }) },
    );
  const stacked = text(LATIN, 20, {}, 'BBBBBBBB EEEE BB EEEE BBBBBB');
  return [
    ...(['just', 'justLow', 'dist'] as const).map((align) =>
      set(
        `break-${align}`,
        align,
        { rows: [{ runs: [fixed('aa bb cc')], br: mark }, { runs: [fixed('dd ee ff')] }] },
        200,
      ),
    ),
    ...(['just', 'justLow', 'thaiDist', 'dist'] as const).map((align) =>
      set(`wrapped-${align}`, align, line(fixed(words))),
    ),
    set('wide', 'just', line(fixed(words)), 170),
    set('double', 'just', line(fixed('aa  bb cc dd ee'))),
    set('hanging', 'just', line(fixed('aa bb cc   dd ee'))),
    set('long', 'just', line(fixed('aaaaaaaa bbbbbbbb'))),
    ...(
      [
        ['word', 'just', 'cccc'],
        ['word', 'justLow', 'cccc'],
        ['word-closing', 'just', 'cccc '],
        ['letter-closing', 'dist', 'c '],
      ] as const
    ).map(([id, align, letters]) =>
      set(`lone-${id}-${align}`, align, {
        rows: [{ runs: [fixed(letters)], br: mark }, { runs: [fixed('bb')] }],
      }),
    ),
    set('lone-kanji', 'just', line(gothic('日本', ENGLISH, {}, 40)), 60),
    set('lone-kanji-dist', 'dist', line(gothic('日本', ENGLISH, {}, 40)), 60),
    set('lone-kanji-tagged', 'just', line(gothic('日本', JAPANESE, {}, 40)), 60),
    set('marker', 'just', { ...line(fixed(words)), marL: 36, indent: -36, marker: 'bullet' }, 166),
    set('sizes', 'dist', line(fixed('ab '), fixed('cd', {}, 40)), 300),
    set('alone', 'dist', line(fixed('a', {}, 40)), 300),
    set('alone-turned', 'dist', line(text(KANJI, 40, {}, '日')), 300, 'eaVert'),
    set('closing', 'dist', line(fixed('ab  ', {}, 40)), 300),
    set('kanji', 'dist', line(text(KANJI, 40, {}, '日本')), 300),
    set(
      'turned',
      'just',
      line(text(KANJI, 40, {}, '日 ab 本 cd 語 ef 文 gh 中 ij 日 ab')),
      300,
      'eaVert',
    ),
    set('turned-dist', 'dist', line(text(KANJI, 40, {}, '日本ab')), 300, 'eaVert'),
    set('stacked', 'just', line(stacked), 300, 'wordArtVert'),
    set('stacked-dist', 'dist', line(stacked), 300, 'wordArtVert'),
    set('no-break', 'just', line(fixed(`aa bb${NBSP}cc dd ee ff gg`))),
    set('tagged', 'just', line(gothic('日本ab cd語日本語日本')), 165),
    set('tagged-latin', 'just', line(gothic('aa bb cc dd ee ff gg'))),
    set('tagged-digits', 'just', line(gothic('日本2024年日本語日本語')), 145),
    set(
      'tagged-sizes',
      'just',
      line(gothic('日本'), gothic('語日', JAPANESE, {}, 30), gothic('本語日本語日本')),
      165,
    ),
    set(
      'tagged-around',
      'just',
      line(gothic('日本語'), gothic('ab cd', ENGLISH), gothic('日本語日本語')),
      165,
    ),
    set(
      'tagged-between',
      'just',
      line(gothic('日本語', ENGLISH), gothic('日本語'), gothic('日本語日本語', ENGLISH)),
      165,
    ),
    set('tagged-break', 'just', {
      rows: [{ runs: [gothic('日本語')], br: mark }, { runs: [gothic('日本語日')] }],
    }),
    set('tagged-hung', 'just', line(gothic('ああ いい うう、ええ おお')), 150),
    set('tagged-fitting', 'just', line(gothic('ああ いい うう、ええ おお')), 170),
    set('tagged-hung-dist', 'dist', line(gothic('ああ いい うう、ええ おお')), 150),
    ...(['just', 'dist'] as const).flatMap((align) => [
      set(`astral-${align}`, align, {
        rows: [{ runs: [gothic(`日本${ROOF}語本日`)], br: mark }, { runs: [fixed('bb')] }],
      }),
      set(`astral-alone-${align}`, align, {
        rows: [{ runs: [gothic(`日${ROOF}語`)], br: mark }, { runs: [fixed('bb')] }],
      }),
    ]),
    ...['abab', 'ab ab'].map((letters, i) =>
      set(`thai-latin-${String(i)}`, 'thaiDist', {
        rows: [{ runs: [fixed(letters, { tag: THAI })], br: mark }, { runs: [fixed('bb')] }],
      }),
    ),
    set('astral-wrapped', 'just', line(gothic(`日本${ROOF}語本日日本${ROOF}語本日`))),
    ...(['justLow', 'thaiDist'] as const).map((align) =>
      set(`tagged-${align}`, align, line(gothic('日本 語日 本語日本語')), 125),
    ),
    set(
      'tagged-turned',
      'just',
      line(gothic('日本語日本語日本語日本語日本語', JAPANESE, {}, 40)),
      300,
      'eaVert',
    ),
    set(
      'tagged-stacked',
      'just',
      line(gothic('日本語日本語日本語日本語日本語', JAPANESE, {}, 40)),
      300,
      'wordArtVert',
    ),
  ];
};

/** What a run that is shaped shares spare room between. */
const shapings = (): readonly BodyProbe[] => {
  const [KO, KHO, NGO, ACUTE] = [0xe01, 0xe02, 0xe07, 0x301].map((code) =>
    String.fromCharCode(code),
  ) as [string, string, string, string];
  const thai = (letters: string, tag = THAI): BodyRun => text('Tahoma', 20, { tag }, letters);
  const shaped = (
    align: 'just' | 'justLow' | 'thaiDist' | 'dist',
    id: string,
    run: BodyRun,
    ends = true,
  ): BodyProbe =>
    body(
      'shaped',
      `shaped-${align}-${id}`,
      {
        rows: ends
          ? [{ runs: [run], br: { face: LATIN, size: 20 } }, { runs: [text(LATIN, 20, {}, 'a')] }]
          : [{ runs: [run] }],
        align,
      },
      { width: 200 },
    );
  const word = KO + KHO + NGO;
  const words = `${word} ${KO + KHO}`;
  const marked = `ab${ACUTE}cd`;
  const markedWords = `ab cd${ACUTE} ab`;
  return [
    shaped('dist', 'marked', fixed(marked)),
    shaped('dist', 'marked-words', fixed(markedWords)),
    shaped('dist', 'thai', thai(word)),
    shaped('dist', 'thai-en', thai(word, ENGLISH)),
    shaped('dist', 'thai-words', thai(words)),
    shaped('just', 'marked', fixed(marked, { tag: JAPANESE })),
    shaped('just', 'marked-words', fixed(markedWords, { tag: JAPANESE })),
    shaped('just', 'thai-ja', thai(word, JAPANESE)),
    shaped('just', 'thai', thai(word)),
    shaped('just', 'thai-words', thai(words)),
    shaped('justLow', 'thai-words', thai(words)),
    shaped('justLow', 'marked-words', fixed(markedWords)),
    shaped('thaiDist', 'thai', thai(word)),
    shaped('thaiDist', 'thai-alt', thai(word, { lang: 'en-US', altLang: 'th-TH' })),
    shaped('thaiDist', 'thai-words', thai(words)),
    shaped('thaiDist', 'thai-digits', thai(`${KO + KHO}12.${NGO}`)),
    shaped('thaiDist', 'last', thai(word), false),
  ];
};

/** Where a run's underline and its strike lie. */
const ruleds = (): readonly BodyProbe[] => {
  const ruled = (
    id: string,
    runs: readonly BodyRun[],
    para: Partial<BodyPara> = {},
    more: Partial<BodyProbe> = {},
  ): BodyProbe => body('ruled', `ruled-${id}`, { ...line(...runs), ...para }, more);
  const arial = (letters: string, more: Partial<BodyRun> = LINE, size = 40): BodyRun =>
    text(LATIN, size, more, letters);
  const kanji = (letters: string, more: Partial<BodyRun> = LINE): BodyRun =>
    text(KANJI, 40, more, letters);
  const low = (more: Partial<BodyRun> = LINE, size = 40): BodyRun => text(LOW_RULED, size, more);
  const upper = { ...LINE, ...SUP };
  const lower = { ...LINE, ...SUB };
  const struck = { struck: true } as const;
  const red = { ...LINE, color: 'FF0000' } as const;
  const blue = { ...LINE, color: '0000FF' } as const;
  const turned = { width: 300, vert: 'eaVert' } as const;
  const narrow = { width: 200 } as const;
  const LONG = 'eeeeeeeeeeeeeee';
  return [
    ruled('two-runs', [arial('ab '), arial('cd')]),
    ruled('two-colours', [
      arial('ab ', { ...LINE, color: 'FF0000' }),
      arial('cd', { ...LINE, color: '0000FF' }),
    ]),
    ruled('before-plain', [arial('ab '), arial('cd', {})]),
    ruled('spaces-between', [arial('ab', {}), arial('   '), arial('cd', {})]),
    ruled('spaces-closing', [arial('ab', {}), arial('   ')]),
    ruled('closing', [arial('ab   ')]),
    ruled('words', [arial('ab cd', { underline: 'words' })]),
    ruled('wrapped', [fixed(WORDS, LINE)], {}, { width: 133 }),
    ruled('justified', [fixed(WORDS, LINE)], { align: 'just' }, { width: 133 }),
    ruled('distributed', [fixed('ab cd', LINE)], { align: 'dist' }, { width: 200 }),
    ruled('sizes-long', [arial('ab'), arial('cdcdcdcdcdcd', LINE, 20)]),
    ruled('sizes-short', [arial('abababab'), arial('c', LINE, 20)]),
    ruled('faces', [arial('ab'), fixed('cd', LINE, 40)]),
    ruled(
      'sizes-wrapped',
      [fixed('aaaa ', LINE, 40), fixed('bbbb cccc dddd', LINE)],
      {},
      {
        width: 170,
      },
    ),
    ruled('closing-sizes', [fixed('ab', LINE, 40), fixed(` c d      ${LONG}`, LINE)], {}, narrow),
    ruled(
      'closing-just',
      [fixed('ab', LINE, 40), fixed(` c d      ${LONG}`, LINE)],
      { align: 'just' },
      narrow,
    ),
    ruled(
      'closing-run',
      [fixed('ab', LINE, 40), fixed(' c d', LINE), fixed('          ', LINE, 40)],
      {},
      narrow,
    ),
    ruled('opening-run', [fixed('     ', LINE, 40), fixed('ab', LINE)], {}, narrow),
    ruled('sup-beside', [arial('ab'), arial('cd', upper)]),
    ruled('sup-between', [arial('ab'), arial('cd', upper), arial('ab', LINE, 20)]),
    ruled('sup-alone', [arial('ab', upper)]),
    ruled('sub-after-plain', [arial('ab', {}), arial('cd', lower)]),
    ruled('sub-beside', [arial('ab'), arial('cd', lower)]),
    ruled('sub-between', [arial('ab'), arial('cd', lower), arial('ab', LINE, 20)]),
    ruled('subs-alike', [arial('ab', lower), arial('cd', { ...lower, struck: true })]),
    ruled('sups-falling', [arial('ab', upper), arial('cd', upper, 20)]),
    ruled('sups-rising', [arial('ab', upper, 20), arial('cd', upper)]),
    ruled('subs-rising', [arial('ab', lower), arial('cd', lower, 20)]),
    ruled('subs-falling', [arial('ab', lower, 20), arial('cd', lower)]),
    ruled('sup-sub', [arial('ab', upper), arial('cd', lower)]),
    ruled('caps', [arial('abCab', { ...LINE, ...CAPS })]),
    ruled('caps-struck', [arial('abCab', { ...struck, ...CAPS })]),
    ruled('struck', [arial('ab ', struck), arial('cdcd  ', struck, 20)]),
    ruled('struck-sup', [arial('ab', struck), arial('cd', { ...struck, ...SUP })]),
    ruled('styles', [arial('ab'), arial('cd', { underline: 'dbl' })]),
    ruled('unlike-colours', [arial('ab', red), arial('cdcd', blue, 20)]),
    ruled('unlike-kinds', [arial('ab'), arial('cdcd', { underline: 'dbl' }, 20)]),
    ruled('unlike-heavy', [arial('cdcd', { underline: 'heavy' }, 20), arial('ab')]),
    ruled('unlike-faces', [arial('ab', red), fixed('cd', blue, 40)]),
    ruled('unlike-between', [arial('ab', red), arial('cd', blue, 20), arial('ab', red, 60)]),
    ruled('unlike-parted', [arial('ab', red), arial('cd', {}), arial('cdcd', blue, 20)]),
    ruled('unlike-sup', [arial('ab', red), arial('cd', { ...blue, ...SUP }), arial('ab', red, 20)]),
    ...(['heavy', 'dbl'] as const).map((underline) =>
      ruled(underline, [arial('ab', { underline }), arial('cdcd', { underline }, 20)]),
    ),
    ruled('kept', [low()]),
    ruled('kept-heavy', [low({ underline: 'heavy' })]),
    ruled('kept-dbl', [low({ underline: 'dbl' })]),
    ruled('kept-tight', [low()], { pct: 50 }),
    ruled('kept-spaced', [low()], { pct: 200 }),
    ruled('kept-sup', [low(upper)]),
    ruled('kept-beside', [low(), arial('abababab')]),
    ruled('kept-inside', [low(LINE, 20), arial('ab', {}, 80)]),
    ruled('kept-turned', [low()], {}, turned),
    ruled('kept-turned-inside', [low(LINE, 20), arial('ab', {}, 80)], {}, turned),
    ruled('turned-kanji', [kanji('日ab')], {}, turned),
    ruled('turned-kanji-first', [kanji('日'), arial('ab')], {}, turned),
    ruled('turned-kanji-last', [arial('abababab'), kanji('日')], {}, turned),
    ruled('turned-sizes', [arial('ab', LINE, 20), arial('cd')], {}, turned),
    ruled('turned-faces', [fixed('ababab', LINE, 40), arial('cd')], {}, turned),
    ruled('turned-sup', [kanji('日'), kanji('本', upper)], {}, turned),
    ruled('turned-sup-alone', [kanji('本', upper)], {}, turned),
    ruled('turned-struck', [kanji('日', struck), arial('ab', struck)], {}, turned),
    ruled('turned-unlike', [arial('cd', blue, 20), arial('ab', red)], {}, turned),
    ruled('turned-unlike-kinds', [arial('ab'), arial('cd', { underline: 'dbl' }, 20)], {}, turned),
    ruled(
      'mirrored-kanji',
      [kanji('日'), arial('ab')],
      {},
      {
        width: 300,
        vert: 'mongolianVert',
      },
    ),
  ];
};

/** What a highlight covers. */
const lights = (): readonly BodyProbe[] => {
  const lit = 'FFFF00';
  const on = (face: string, letters = 'ab', size = 40, more: Partial<BodyRun> = {}): BodyRun =>
    text(face, size, { lit, ...more }, letters);
  const pair = (id: string, para: BodyPara, pct = 100, more: Partial<BodyProbe> = {}): BodyProbe =>
    twice('lit', id, para, pct, more);
  const one = (
    id: string,
    runs: readonly BodyRun[],
    para: Partial<BodyPara> = {},
    more: Partial<BodyProbe> = {},
  ): BodyProbe => body('lit', id, { ...line(...runs), ...para }, more);
  const turned = { width: 300, vert: 'eaVert' } as const;
  return [
    ...[50, 200].map((pct) => pair('arial', line(on(LATIN)), pct)),
    pair('deep', line(on(DEEP))),
    pair('gothic', line(on(KANJI)), 150),
    pair('lit-arial-courier', line(on(LATIN), on(FIXED, 'cd'))),
    pair('lit-impact-courier', line(on('Impact'), on(FIXED, 'cd')), 120),
    pair('lit-arial-deep', line(on(LATIN), on(DEEP, 'cd', 20))),
    pair('lit-sup', line(on(LATIN, 'ab', 40, SUP))),
    pair('lit-sup-mark', {
      ...line(on(LATIN, 'ab', 40, SUP)),
      mark: { face: LATIN, size: 40 },
    }),
    pair('lit-sup-beside', line(on(LATIN, 'ab', 40, SUP), on(LATIN, 'cd', 20))),
    pair('lit-mark', { ...line(on(LATIN)), mark: { face: DEEP, size: 10 } }),
    ...[100, 150].map((pct) =>
      pair('lit-marker', { ...line(on(LATIN)), ...beside(DEEP, 200) }, pct),
    ),
    pair('lit-caps', line(on(FIXED, 'aaaaaaaaaaaaaaaa', 20, CAPS)), 100, { width: 100 }),
    one('lit-before-plain', [on(LATIN, 'ab '), text(LATIN, 40, {}, 'cd')]),
    one('lit-two-colours', [on(LATIN, 'ab '), on(LATIN, 'cd', 40, { lit: '00FF00' })]),
    one('lit-wrapped', [on(FIXED, `${WORDS}  `, 20)], {}, { width: 133 }),
    one('lit-hanging', [on(FIXED, 'aaaa bbbb   cc', 20)], { align: 'r' }, { width: 133 }),
    one('lit-justified', [on(FIXED, WORDS, 20)], { align: 'just' }, { width: 133 }),
    body('lit', 'lit-break', {
      rows: [
        { runs: [on(FIXED, 'aa bb   ', 20)], br: { face: LATIN, size: 20 } },
        { runs: [on(FIXED, 'cc', 20)] },
      ],
    }),
    ...[100, 150].map((pct) => pair('lit-turned', line(on(LATIN)), pct, turned)),
    pair('lit-turned-kanji', line(on(KANJI, '日ab')), 120, turned),
    pair('lit-turned-sizes', line(on(LATIN, 'ab', 20), on(FIXED, 'cd')), 100, turned),
    pair('lit-turned-sup', line(on(LATIN, 'ab', 40, SUP), on(LATIN, 'cd')), 100, turned),
    pair('lit-mirrored', line(on(KANJI, '日'), on(LATIN, 'cd')), 120, {
      width: 300,
      vert: 'mongolianVert',
    }),
  ];
};

/** The rules of glyphs stacked down a column, whose left sides take a baseline's place. */
const columnRules = (): readonly BodyProbe[] => {
  const ruled = (
    id: string,
    runs: readonly BodyRun[],
    para: Partial<BodyPara> = {},
    vert: BodyProbe['vert'] = 'wordArtVert',
  ): BodyProbe =>
    body('columnRuled', `column-${id}`, { ...line(...runs), ...para }, { width: 300, vert });
  const under = (letters: string, more: Partial<BodyRun> = {}, size = 40): BodyRun =>
    text(LATIN, size, { ...LINE, ...more }, letters);
  const kanji = (letters: string, more: Partial<BodyRun> = {}): BodyRun =>
    text(KANJI, 40, { ...LINE, ...more }, letters);
  const struck = (letters: string, more: Partial<BodyRun> = {}, size = 40): BodyRun =>
    text(LATIN, size, { struck: true, ...more }, letters);
  const [red, blue] = [{ color: 'FF0000' }, { color: '0000FF' }] as const;
  return [
    ruled('one', [under('ab')]),
    ruled('widths', [under('iW')]),
    ruled('sizes', [under('W', {}, 20), under('i')]),
    ruled('sizes-back', [under('i'), under('W', {}, 20)]),
    ruled('sizes-wide', [under('W', {}, 20), under('W')]),
    ruled('faces', [under('ab'), fixed('ab', LINE, 80)]),
    ruled('faces-wide', [fixed('ab', LINE), under('W')]),
    ruled('sup-alone', [under('b', SUP)]),
    ruled('sup-beside', [under('b'), under('W', SUP)]),
    ruled('sup-low', [under('i'), under('W', { shift: 5000 })]),
    ruled('sub-beside', [under('b'), under('a', SUB, 80)]),
    ruled('caps', [under('ab', CAPS)]),
    ruled('unlike', [under('b', red), under('W', blue)]),
    ruled('unlike-kinds', [under('ab'), under('cd', { underline: 'dbl' }, 20)]),
    ruled('parted', [under('b', red), text(LATIN, 40, {}, 'W'), under('i', blue)]),
    ruled('words', [under('ab ab', { underline: 'words' })]),
    ruled('heavy', [under('ab', { underline: 'heavy' })]),
    ruled('dbl', [under('ab', { underline: 'dbl' })]),
    ruled('wrapped', [under('abab ababab abab')]),
    ruled('closing', [under('ab  ')]),
    ruled('spaced', [under('ab')], { pct: 200 }),
    ruled('rtl', [under('Wi')], {}, 'wordArtVertRtl'),
    ruled('wide', [under('@', {}, 80)]),
    ruled('kanji', [kanji('日a')]),
    ruled('kanji-narrow', [kanji('a')]),
    ruled('kanji-inside', [kanji('日'), text(LATIN, 80, {}, 'W')]),
    ruled('kanji-beside', [kanji('日'), under('W')]),
    ruled('kanji-sup', [kanji('日', SUP)]),
    ruled('kanji-sub', [text(KANJI, 80, { ...LINE, ...SUB }, '日')]),
    ruled('kanji-heavy', [kanji('日', { underline: 'heavy' })]),
    ruled('kanji-tight', [kanji('日')], { pct: 50 }),
    ruled('kanji-spaced', [kanji('日')], { pct: 200 }),
    ruled('struck', [struck('iW')]),
    ruled('struck-spaces', [struck('b  b  ')]),
    ruled('struck-sizes', [struck('W'), struck('W', {}, 20)]),
    ruled('struck-sup', [struck('b', SUP), struck('d')]),
    ruled('struck-caps', [struck('bD', CAPS)]),
    ruled('struck-kanji', [text(KANJI, 40, { struck: true }, '日a')]),
    ruled('struck-rtl', [struck('Wi')], { pct: 200 }, 'wordArtVertRtl'),
  ];
};

/** What a highlight covers of a column of stacked glyphs. */
const columnLights = (): readonly BodyProbe[] => {
  const lit = 'FFFF00';
  const lights = (
    id: string,
    runs: readonly BodyRun[],
    para: Partial<BodyPara> = {},
    vert: BodyProbe['vert'] = 'wordArtVert',
  ): BodyProbe =>
    body('columnLit', `column-lit-${id}`, { ...line(...runs), ...para }, { width: 300, vert });
  const on = (letters: string, more: Partial<BodyRun> = {}, size = 40): BodyRun =>
    text(LATIN, size, { lit, ...more }, letters);
  return [
    lights('wide', [on('W')]),
    lights('narrow', [on('i')]),
    lights('widths', [on('iW')]),
    lights('sizes', [on('i'), on('W', {}, 20)]),
    lights('sizes-wide', [on('W'), on('W', {}, 20)]),
    lights('plain-beside', [on('i'), text(LATIN, 40, {}, 'W')]),
    lights('mark-size', [on('W')], { mark: { face: LATIN, size: 20 } }),
    lights('mark-face', [on('i')], { mark: { face: FIXED, size: 40 } }),
    lights('faces', [on('ab'), fixed('cd', { lit: '00FF00' }, 80)]),
    lights('one-width', [fixed('ab', { lit }, 80)]),
    lights('kanji', [text(KANJI, 40, { lit }, '日a')]),
    lights('sup-alone', [on('W', SUP)]),
    lights('sup-beside', [on('b', SUP), on('d')]),
    lights('caps', [on('ab', CAPS)]),
    lights('wrapped', [on('abab ababab abab')]),
    lights('closing', [on('ab  ')]),
    ...[50, 200].map((pct) => lights(`spaced-${String(pct)}`, [on('W')], { pct })),
    lights('rtl', [on('Wi')], { pct: 150 }, 'wordArtVertRtl'),
  ];
};

export const BODIES: readonly BodyProbe[] = [
  ...openings(),
  ...sizes(),
  ...mixtures(),
  ...turnings(),
  ...columns(),
  ...sides(),
  ...tags(),
  ...alignments(),
  ...blocks(),
  ...hyphens(),
  ...stretches(),
  ...ruleds(),
  ...lights(),
  ...columnRules(),
  ...columnLights(),
];

/** In a deck read last: once a session has shaped text, it draws even plain text as glyph ids. */
export const SHAPED: readonly BodyProbe[] = shapings();

/** The faces the ruled probes are set in, each alone in a stacked cell with room for its own rules. */
export const RULED_FACES: readonly string[] = [LATIN, FIXED, KANJI, LOW_RULED];
export const RULED_SIZE = 100;
export const OWN_RULES: readonly BodyProbe[] = RULED_FACES.map((face) =>
  body('ruled', face, line(text(face, RULED_SIZE, { ...LINE, struck: true }, 'i')), {
    vert: 'wordArtVert',
  }),
);

const tagXml = ({ lang, altLang }: Tag): string =>
  (lang === undefined ? '' : ` lang="${lang}"`) +
  (altLang === undefined ? '' : ` altLang="${altLang}"`);

const propsXml = (
  tag: string,
  { face, size, shift }: BodyMark,
  attrs = '',
  paint = '',
  language = ENGLISH,
): string =>
  `<a:${tag}${tagXml(language)}` +
  ` sz="${String(size * 100)}"${shift === undefined ? '' : ` baseline="${String(shift)}"`}${attrs}>` +
  `${paint}<a:latin typeface="${face}"/><a:ea typeface="${face}"/></a:${tag}>`;

function runXml(run: BodyRun): string {
  const solid = (color: string): string => `<a:srgbClr val="${color}"/>`;
  const attrs =
    (run.smallCaps === true ? ' cap="small"' : '') +
    (run.underline === undefined ? '' : ` u="${run.underline}"`) +
    (run.struck === undefined ? '' : ' strike="sngStrike"');
  const paint =
    (run.color === undefined ? '' : `<a:solidFill>${solid(run.color)}</a:solidFill>`) +
    (run.lit === undefined ? '' : `<a:highlight>${solid(run.lit)}</a:highlight>`);
  const props = propsXml('rPr', run, attrs, paint, run.tag);
  // Thai is set in the complex-script face, which every other probe can leave out.
  const shaped = /\p{Script=Thai}/u.test(run.text)
    ? props.replace('</a:rPr>', `<a:cs typeface="${run.face}"/></a:rPr>`)
    : props;
  return `<a:r>${shaped}<a:t>${run.text}</a:t></a:r>`;
}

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
        (para.before === undefined ? '' : spacingXml('spcBef', para.before)) +
        (para.after === undefined ? '' : spacingXml('spcAft', para.after)) +
        markerXml(para.marker) +
        (para.inherits === undefined ? '' : `<a:defRPr${tagXml(para.inherits)}/>`);
      const rows = para.rows
        .map(
          ({ runs, br: ends }) =>
            runs.map(runXml).join('') +
            (ends === undefined ? '' : `<a:br>${propsXml('rPr', ends)}</a:br>`),
        )
        .join('');
      const end = para.mark === undefined ? '' : propsXml('endParaRPr', para.mark);
      return `<a:p><a:pPr${attrs}>${kids}</a:pPr>${rows}${end}</a:p>`;
    })
    .join('');
}

/** The attributes of a body besides its zero insets. */
export const bodyAttrs = ({ vert, kept, centred, unwrapped }: BodyProbe): string =>
  (vert === undefined ? '' : ` vert="${vert}"`) +
  (unwrapped === true ? ' wrap="none"' : '') +
  (centred === true ? ' anchorCtr="1"' : '') +
  (kept === true ? ' spcFirstLastPara="1"' : '');

export const bodyShape = (probe: BodyProbe): string =>
  textBox(2, 'body', LEFTS[0], 't', bodyXml(probe), bodyAttrs(probe), probe.width);

/** A place on the slide, in points, as a distance along a body's lines and across its stack. */
export function placed(
  { vert, width }: BodyProbe,
  x: number,
  y: number,
): readonly [along: number, across: number] {
  if (vert === undefined) return [x - LEFTS[0], y - TOP];
  const mirrored = vert === 'mongolianVert' || vert === 'wordArtVert';
  return [y - TOP, mirrored ? x - LEFTS[0] : LEFTS[0] + width - x];
}
