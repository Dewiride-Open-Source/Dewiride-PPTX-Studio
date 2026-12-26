/**
 * Experiment C10 - how tall a table's rows are, how wide its columns, and where a cell's text goes.
 *
 * One table per slide, set in Courier New so every width is arithmetic. `models.ts` lays a probe
 * out under each reading, and `analyse.ts` scores them.
 */

export const EMU_PER_POINT = 12700;

/* -------------------------------------------------------------------------- */
/* the tables                                                                 */
/* -------------------------------------------------------------------------- */

/** Spacing in percent of the line, or in points. */
export type Space = { readonly pct: number } | { readonly pts: number };

export interface Para {
  /** `\n` is an `a:br`; an empty string is a paragraph with no run. */
  readonly text: string;
  readonly sz?: number;
  readonly before?: Space;
  readonly after?: Space;
  readonly line?: Space;
  readonly align?: 'l' | 'ctr' | 'r';
  readonly rtl?: boolean;
  /** `a:endParaRPr/@sz`; absent writes no `a:endParaRPr`. */
  readonly end?: number;
}

export interface Cell {
  readonly paras?: readonly Para[];
  /** `[rowSpan, gridSpan]`. */
  readonly span?: readonly [number, number];
  readonly margins?: { l?: number; t?: number; r?: number; b?: number };
  readonly anchor?: 't' | 'ctr' | 'b' | 'just' | 'dist';
  readonly anchorCtr?: boolean;
  readonly vert?: string;
  readonly horzOverflow?: string;
  /** Attributes and children of the cell's `a:bodyPr`. */
  readonly body?: { readonly attrs: Readonly<Record<string, string>>; readonly inner?: string };
  /**
   * What is not written: the cell's `a:txBody`, or the whole `a:tc`, which only a row's last may
   * lack.
   */
  readonly without?: 'body' | 'cell';
}

export interface Transform {
  readonly off: readonly [number, number];
  readonly ext: readonly [number, number];
  readonly rot?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
}

export interface Group extends Transform {
  readonly chOff: readonly [number, number];
  readonly chExt: readonly [number, number];
}

export type Question =
  | 'grow'
  | 'lastLine'
  | 'edges'
  | 'excess'
  | 'order'
  | 'floor'
  | 'body'
  | 'anchor'
  | 'anchorCtr'
  | 'vertical'
  | 'margins'
  | 'align'
  | 'frame'
  | 'edge'
  | 'group'
  | 'longWord'
  | 'bare';

export interface Probe {
  readonly id: string;
  readonly asks: Question;
  readonly cols: readonly number[];
  readonly rows: readonly number[];
  readonly cells: Readonly<Record<string, Cell>>;
  readonly rtl?: boolean;
  /** The frame as written, when it is not the grid at the origin. */
  readonly frame?: Transform;
  /** The groups the frame sits in, outermost first. */
  readonly groups?: readonly Group[];
}

export const ORIGIN = 72;

const p = (text: string, more: Omit<Para, 'text'> = {}): Para => ({ text, ...more });
const lines = (n: number, tag: string): Para[] =>
  Array.from({ length: n }, (_, i) => p(`${tag}${String(i + 1)}`));
const one = (id: string, asks: Question, cell: Cell, rows = [20], cols = [120]): Probe => ({
  id,
  asks,
  cols,
  rows,
  cells: { '0,0': cell },
});
const grow = (id: string, ...paras: Para[]): Probe => one(id, 'grow', { paras });
const spaced = (id: string, line: Space): Probe =>
  one(id, 'lastLine', { paras: [p('aa bb cc dd ee ff gg hh', { line })] });

/** A cell spanning `over` rows from `from` with `n` lines, beside one line in every row. */
function tall(
  id: string,
  asks: Question,
  rows: readonly number[],
  spans: readonly (readonly [from: number, over: number, n: number])[],
  others: Readonly<Record<number, number>> = {},
): Probe {
  const cells: Record<string, Cell> = {};
  spans.forEach(([from, over, n], col) => {
    cells[`${String(from)},${String(col)}`] = {
      paras: lines(n, 'st'[col] ?? 'u'),
      span: [over, 1],
    };
  });
  rows.forEach((_, row) => {
    cells[`${String(row)},${String(spans.length)}`] = {
      paras: lines(others[row] ?? 1, `r${String(row)}`),
    };
  });
  return { id, asks, cols: Array.from({ length: spans.length + 1 }, () => 100), rows, cells };
}

/** Columns under a second row of cells with no margins, which shows each one's drawn width. */
function columns(
  id: string,
  cols: readonly number[],
  cells: Readonly<Record<string, Cell>>,
): Probe {
  const bare = Object.fromEntries(
    cols.map((_, col) => [
      `1,${String(col)}`,
      { paras: [p('', { end: 6 })], margins: { l: 0, r: 0 } },
    ]),
  );
  return { id, asks: 'floor', cols, rows: [30, 20], cells: { ...cells, ...bare } };
}
const wide = (over: number, l: number, r: number): Cell => ({
  paras: [p('a')],
  span: [1, over],
  margins: { l, r },
});

const LONG = 'Incomprehensibilitiesofaverylongword';
const SENTENCE = 'one two three four five six';
const body = (
  id: string,
  attrs: Readonly<Record<string, string>>,
  inner?: string,
  text = SENTENCE,
): Probe =>
  one(
    id,
    'body',
    { paras: [p(text)], body: { attrs, ...(inner === undefined ? {} : { inner }) } },
    [80],
  );
const turned = (id: string, vert: string, cell: Partial<Cell> = {}, rows = [60, 30]): Probe => ({
  id,
  asks: 'vertical',
  cols: [90, 60],
  rows,
  cells: {
    '0,0': { paras: [p(SENTENCE)], vert, ...cell },
    '1,0': { paras: [p('x')] },
    '1,1': { paras: [p('y')] },
  },
});
const GRID = {
  cols: [80, 40],
  rows: [40, 30],
  cells: { '0,0': { paras: [p('aa')] }, '1,1': { paras: [p('dd')] } },
};
const framed = (id: string, frame: Omit<Transform, 'off' | 'ext'> & Partial<Transform>): Probe => ({
  id,
  asks: 'frame',
  ...GRID,
  frame: { off: [ORIGIN, ORIGIN], ext: [120, 70], ...frame },
});
const group = (
  off: readonly [number, number],
  ext: readonly [number, number],
  chOff: readonly [number, number],
  chExt: readonly [number, number],
  more: Partial<Group> = {},
): Group => ({
  off,
  ext,
  chOff,
  chExt,
  ...more,
});
const grouped = (
  id: string,
  groups: readonly Group[],
  frame: Transform = { off: [100, 90], ext: [120, 70] },
): Probe => ({
  id,
  asks: 'group',
  ...GRID,
  frame,
  groups,
});
const rtlTable = (
  id: string,
  asks: Question,
  rtl: boolean,
  margins: Cell['margins'],
  para: Omit<Para, 'text'> = {},
): Probe => ({
  id,
  asks,
  cols: [160, 80],
  rows: [40, 40],
  rtl,
  cells: {
    '0,0': { paras: [p('abc', para)], ...(margins === undefined ? {} : { margins }) },
    '1,0': { paras: [p('m')] },
    '1,1': { paras: [p('n')] },
  },
});

/** A cell that holds nothing next to one that needs almost nothing. */
const beside = (id: string, cell: Cell, height = 5): Probe => ({
  id,
  asks: 'bare',
  cols: [80, 60],
  rows: [height, 30],
  cells: {
    '0,0': { paras: [p('', { end: 1 })], margins: { t: 0, b: 0 } },
    '0,1': cell,
    '1,0': { paras: [p('x')] },
    '1,1': { paras: [p('y')] },
  },
});

export const PROBES: readonly Probe[] = [
  grow('g-one', p('a1')),
  grow('g-three', p('a1'), p('a2'), p('a3')),
  grow('g-wrap', p('aaaa bbbb cccc dddd eeee ffff')),
  grow('g-break', p('aa\nbb')),
  grow('g-break-twice', p('aa\n\nbb')),
  grow('g-break-last', p('aa\n')),
  grow('g-break-first', p('\naa')),
  grow('g-break-sizes', p('aa', { sz: 20 }), p('bb\ncc', { sz: 8 })),
  grow('g-big', p('Ab', { sz: 40 })),
  grow('g-small', p('small', { sz: 6 })),
  grow('g-empty-mark', p('', { end: 24 })),
  grow('g-empty-bare', p('')),
  grow('g-empty-between', p('a1'), p('', { end: 10 }), p('a3')),
  one('g-margins', 'grow', { paras: lines(2, 'a'), margins: { l: 10, t: 10, r: 5, b: 20 } }),
  one('g-margins-none', 'grow', { paras: lines(2, 'a'), margins: { l: 0, t: 0, r: 0, b: 0 } }),
  {
    id: 'g-tallest',
    asks: 'grow',
    cols: [80, 80, 80],
    rows: [20, 20],
    cells: {
      '0,0': { paras: lines(2, 'a') },
      '0,1': { paras: lines(4, 'b') },
      '0,2': { paras: lines(1, 'c') },
      '1,1': { paras: lines(1, 'd') },
    },
  },
  {
    id: 'g-wide-span',
    asks: 'grow',
    cols: [70, 70],
    rows: [20, 20],
    cells: {
      '0,0': { paras: [p('aaaa bbbb cccc dddd')], span: [1, 2] },
      '1,0': { paras: [p('x')] },
    },
  },

  spaced('k-pct-80', { pct: 80 }),
  spaced('k-pct-105', { pct: 105 }),
  spaced('k-pct-150', { pct: 150 }),
  spaced('k-pct-300', { pct: 300 }),
  spaced('k-pts-8', { pts: 8 }),
  spaced('k-pts-20', { pts: 20 }),
  one('k-two', 'lastLine', {
    paras: [p('a1', { line: { pct: 200 } }), p('a2', { line: { pct: 150 }, sz: 20 })],
  }),
  one(
    'k-bottom',
    'lastLine',
    { paras: [p('a1', { line: { pct: 200 } }), p('a2', { line: { pct: 200 } })], anchor: 'b' },
    [90],
  ),
  one('k-centre', 'lastLine', { paras: [p('a1', { line: { pct: 300 } })], anchor: 'ctr' }, [90]),

  one('e-before', 'edges', { paras: [p('a1', { before: { pts: 12 } })] }),
  one('e-after', 'edges', { paras: [p('a1', { after: { pts: 12 } })] }),
  one('e-both', 'edges', {
    paras: [
      p('a1', { before: { pts: 6 }, after: { pts: 9 } }),
      p('a2', { before: { pts: 6 }, after: { pts: 9 } }),
    ],
  }),
  one('e-before-pct', 'edges', {
    paras: [p('a1', { before: { pct: 100 } }), p('a2', { before: { pct: 50 } })],
  }),
  one(
    'e-bottom',
    'edges',
    { paras: [p('a1', { before: { pts: 12 }, after: { pts: 9 } })], anchor: 'b' },
    [80],
  ),

  tall('s-even', 'excess', [36, 36], [[0, 2, 6]]),
  tall('s-rising', 'excess', [36, 72], [[0, 2, 9]]),
  tall('s-falling', 'excess', [72, 36], [[0, 2, 9]]),
  tall('s-three', 'excess', [30, 30, 30], [[0, 3, 9]]),
  tall('s-tail', 'excess', [30, 30, 30, 30], [[0, 3, 9]]),
  tall('s-head', 'excess', [30, 30, 30, 30], [[1, 3, 9]]),
  tall('s-other-grows', 'excess', [30, 30, 30], [[0, 3, 9]], { 1: 3 }),
  tall('s-zero', 'excess', [0, 0, 0], [[0, 3, 9]]),
  tall('s-fits', 'excess', [60, 60], [[0, 2, 5]]),
  tall(
    'o-short-first',
    'order',
    [30, 30, 30],
    [
      [0, 2, 7],
      [0, 3, 10],
    ],
  ),
  tall(
    'o-long-first',
    'order',
    [30, 30, 30],
    [
      [0, 3, 10],
      [0, 2, 7],
    ],
  ),
  tall(
    'o-staggered',
    'order',
    [30, 30, 30, 30],
    [
      [0, 2, 6],
      [1, 3, 12],
    ],
  ),
  tall(
    'o-staggered-long-first',
    'order',
    [30, 30, 30, 30],
    [
      [0, 4, 14],
      [1, 2, 8],
    ],
  ),
  {
    id: 'o-block',
    asks: 'order',
    cols: [60, 60, 60],
    rows: [20, 20, 20],
    cells: {
      '0,0': { paras: lines(6, 's'), span: [2, 2] },
      '0,2': { paras: lines(1, 'a') },
      '1,2': { paras: lines(7, 't'), span: [2, 1] },
      '2,0': { paras: lines(1, 'c') },
    },
  },

  columns('w-narrow', [10, 100, 10], { '0,0': { paras: [p('a')] }, '0,2': { paras: [p('c')] } }),
  columns('w-bare', [0, 100, 1], {}),
  columns('w-span-equal', [4, 4, 100], { '0,0': wide(2, 20, 20) }),
  columns('w-span-unequal', [4, 4, 100], { '0,0': wide(2, 30, 10) }),
  columns('w-span-three', [4, 4, 4, 100], { '0,0': wide(3, 30, 10) }),
  columns('w-span-first-wide', [60, 4, 60], { '0,0': wide(2, 30, 10) }),
  columns('w-span-last-wide', [4, 60, 60], { '0,0': wide(2, 30, 10) }),
  {
    id: 'w-span-middle-none',
    asks: 'floor',
    cols: [40, 0, 40, 20],
    rows: [30],
    cells: { '0,0': wide(3, 7.2, 7.2) },
  },
  { ...columns('w-span-rtl', [4, 4, 100], { '0,0': wide(2, 30, 10) }), rtl: true },

  body('b-none', {}),
  body('b-insets', { lIns: '381000', tIns: '254000', rIns: '0', bIns: '0' }),
  body('b-anchor', { anchor: 'b' }),
  body('b-anchor-ctr', { anchorCtr: '1' }, undefined, 'ab'),
  body('b-wrap', { wrap: 'none' }),
  body('b-vert', { vert: 'vert' }),
  body('b-rot', { rot: '2700000' }),
  body('b-columns', { numCol: '2', spcCol: '0' }),
  body('b-shrink', {}, '<a:normAutofit fontScale="50000" lnSpcReduction="20000"/>'),
  body('b-grow', {}, '<a:spAutoFit/>'),
  body('b-clip', { vertOverflow: 'clip', horzOverflow: 'clip' }, undefined, LONG),
  one('b-first-last', 'body', {
    paras: [p('a1', { before: { pts: 12 }, after: { pts: 9 }, line: { pct: 200 } })],
    body: { attrs: { spcFirstLastPara: '1' } },
  }),

  one('a-ctr', 'anchor', { paras: lines(2, 'a'), anchor: 'ctr' }, [80]),
  one('a-b', 'anchor', { paras: lines(2, 'a'), anchor: 'b' }, [80]),
  one('a-just', 'anchor', { paras: lines(2, 'a'), anchor: 'just' }, [80]),
  one('a-dist', 'anchor', { paras: lines(2, 'a'), anchor: 'dist' }, [80]),
  one(
    'a-ctr-margins',
    'anchor',
    { paras: lines(2, 'a'), anchor: 'ctr', margins: { t: 20, b: 0 } },
    [80],
  ),
  {
    id: 'a-merged',
    asks: 'anchor',
    cols: [80, 80],
    rows: [40, 50],
    cells: {
      '0,0': { paras: [p('aa')], span: [2, 1], anchor: 'ctr' },
      '0,1': { paras: [p('b')], anchor: 'b' },
      '1,1': { paras: [p('c')], anchor: 'ctr' },
    },
  },
  one('c-left', 'anchorCtr', { paras: [p('ab')], anchorCtr: true }, [40]),
  one('c-two', 'anchorCtr', { paras: [p('ab'), p('abcdef')], anchorCtr: true }, [60]),
  one('c-wrapped', 'anchorCtr', { paras: [p(SENTENCE)], anchorCtr: true }, [60]),

  ...['vert', 'vert270', 'eaVert', 'mongolianVert'].map((v) => turned(`v-${v}`, v)),
  turned('v-margins', 'vert', { margins: { l: 0, t: 10, r: 20, b: 0 } }),
  turned('v-margins-270', 'vert270', { margins: { l: 0, t: 10, r: 20, b: 0 } }),
  turned('v-ctr', 'vert', { paras: [p('ab')], anchor: 'ctr' }),
  turned('v-b', 'vert', { paras: [p('ab')], anchor: 'b' }),
  turned('v-beside', 'vert', { paras: [p('one two')] }, [20, 30]),
  {
    id: 'v-only',
    asks: 'vertical',
    cols: [90, 60],
    rows: [10, 30],
    cells: {
      '0,0': { paras: [p('ab')], vert: 'vert' },
      '0,1': { paras: [p('cd', { sz: 24 })], vert: 'vert270' },
      '1,0': { paras: [p('x')] },
      '1,1': { paras: [p('y')] },
    },
  },
  {
    id: 'v-only-tall',
    asks: 'vertical',
    cols: [90, 60],
    rows: [50, 30],
    cells: {
      '0,0': { paras: [p('ab')], vert: 'vert' },
      '0,1': { paras: [p('cd')], vert: 'vert270' },
      '1,0': { paras: [p('x')] },
      '1,1': { paras: [p('y')] },
    },
  },

  rtlTable('m-ltr', 'margins', false, { l: 40, r: 0 }),
  rtlTable('m-rtl', 'margins', true, { l: 40, r: 0 }),
  rtlTable('m-rtl-r', 'margins', true, { l: 0, r: 40 }, { align: 'r' }),
  rtlTable('m-rtl-para', 'align', true, undefined, { rtl: true }),
  rtlTable('m-rtl-para-l', 'align', true, undefined, { rtl: true, align: 'l' }),
  rtlTable('m-ltr-para', 'align', false, undefined, { rtl: true }),
  rtlTable('m-ltr-para-r', 'align', false, undefined, { rtl: true, align: 'r' }),
  rtlTable('m-rtl-plain-r', 'align', true, undefined, { align: 'r' }),

  framed('f-turn-90', { rot: 90 }),
  framed('f-turn-30', { rot: 30 }),
  framed('f-flip-h', { flipH: true }),
  framed('f-flip-v', { flipV: true }),
  framed('f-larger', { ext: [240, 140] }),
  framed('f-larger-turned', { ext: [240, 140], rot: 90 }),
  { ...framed('r-as-grid', {}), asks: 'edge', rtl: true },
  { ...framed('r-larger', { ext: [240, 140] }), asks: 'edge', rtl: true },
  { ...framed('r-smaller', { ext: [60, 40] }), asks: 'edge', rtl: true },
  { ...framed('r-ltr-smaller', { ext: [60, 40] }), asks: 'edge' },
  { ...columns('r-grown', [4, 4, 100], { '0,0': wide(2, 30, 10) }), asks: 'edge', rtl: true },

  grouped('n-plain', [group([72, 72], [240, 140], [72, 72], [240, 140])]),
  grouped('n-moved', [group([172, 132], [240, 140], [72, 72], [240, 140])]),
  grouped('n-twice', [group([72, 72], [480, 280], [72, 72], [240, 140])]),
  grouped('n-half', [group([72, 72], [120, 280], [72, 72], [240, 140])]),
  grouped('n-turn-90', [group([72, 72], [240, 140], [72, 72], [240, 140], { rot: 90 })]),
  grouped('n-turn-30', [group([72, 72], [240, 140], [72, 72], [240, 140], { rot: 30 })]),
  grouped('n-flip-h', [group([72, 72], [240, 140], [72, 72], [240, 140], { flipH: true })]),
  grouped('n-flip-v', [group([72, 72], [240, 140], [72, 72], [240, 140], { flipV: true })]),
  grouped('n-larger-turn-90', [group([72, 72], [240, 140], [72, 72], [240, 140], { rot: 90 })], {
    off: [100, 90],
    ext: [180, 100],
  }),
  grouped('n-larger-flip-h', [group([72, 72], [240, 140], [72, 72], [240, 140], { flipH: true })], {
    off: [100, 90],
    ext: [180, 100],
  }),
  grouped('n-twice-turn-90', [group([72, 72], [480, 280], [72, 72], [240, 140], { rot: 90 })]),
  grouped('n-nested', [
    group([72, 72], [480, 280], [0, 0], [240, 140]),
    group([10, 10], [100, 100], [72, 72], [200, 200]),
  ]),

  one('l-plain', 'longWord', { paras: [p(LONG)] }),
  one('l-overflow', 'longWord', { paras: [p(LONG)], horzOverflow: 'overflow' }),
  one('l-clip', 'longWord', { paras: [p(LONG)], horzOverflow: 'clip' }),
  one('l-after', 'longWord', { paras: [p(`ab ${LONG} cd`)] }),
  one('l-narrow', 'longWord', { paras: [p('abc')] }, [20], [18]),

  one('x-body', 'bare', { without: 'body' }, [10]),
  beside('x-body-beside', { without: 'body' }),
  beside('x-body-margins', { without: 'body', margins: { t: 0, b: 12 } }),
  beside('x-cell', { without: 'cell' }),
  beside('x-tall', { without: 'body' }, 40),
];

/* -------------------------------------------------------------------------- */
/* the markup                                                                 */
/* -------------------------------------------------------------------------- */

const emu = (points: number): string => String(Math.round(points * EMU_PER_POINT));
const attrs = (all: Readonly<Record<string, string | undefined>>): string =>
  Object.entries(all)
    .filter(([, value]) => value !== undefined)
    .map(([name, value]) => ` ${name}="${String(value)}"`)
    .join('');

const FACE = '<a:latin typeface="Courier New"/><a:cs typeface="Courier New"/>';
const runProps = (tag: string, sz: number): string =>
  `<a:${tag} lang="en-US" sz="${String(sz * 100)}">${FACE}</a:${tag}>`;

function spaceXml(tag: string, space: Space | undefined): string {
  if (space === undefined) return '';
  const inner =
    'pct' in space
      ? `<a:spcPct val="${String(space.pct * 1000)}"/>`
      : `<a:spcPts val="${String(space.pts * 100)}"/>`;
  return `<a:${tag}>${inner}</a:${tag}>`;
}

function paraXml(para: Para): string {
  const sz = para.sz ?? 12;
  const inner =
    spaceXml('lnSpc', para.line) + spaceXml('spcBef', para.before) + spaceXml('spcAft', para.after);
  const own = attrs({ algn: para.align, rtl: para.rtl === undefined ? undefined : '1' });
  const pPr = inner === '' && own === '' ? '' : `<a:pPr${own}>${inner}</a:pPr>`;
  const runs = para.text
    .split('\n')
    .map((text) => (text === '' ? '' : `<a:r>${runProps('rPr', sz)}<a:t>${text}</a:t></a:r>`))
    .join(`<a:br>${runProps('rPr', sz)}</a:br>`);
  const end = para.end === undefined ? '' : runProps('endParaRPr', para.end);
  return `<a:p>${pPr}${runs}${end}</a:p>`;
}

/** The paint that names the cell at (row, col) in the export. */
export const cellColor = (row: number, col: number): string =>
  `E0${(0xc0 + row).toString(16).toUpperCase()}${(0xc0 + col).toString(16).toUpperCase()}`;

function cellXml(probe: Probe, row: number, col: number): string {
  const covering = anchorOf(probe, row, col);
  if (covering !== null && (covering[0] !== row || covering[1] !== col)) {
    const merged = {
      hMerge: covering[1] === col ? undefined : '1',
      vMerge: covering[0] === row ? undefined : '1',
    };
    return `<a:tc${attrs(merged)}><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>`;
  }
  const cell = probe.cells[`${String(row)},${String(col)}`] ?? {};
  if (cell.without === 'cell') return '';
  const [rowSpan, gridSpan] = cell.span ?? [1, 1];
  const span = attrs({
    rowSpan: rowSpan === 1 ? undefined : String(rowSpan),
    gridSpan: gridSpan === 1 ? undefined : String(gridSpan),
  });
  const paras = (cell.paras ?? [{ text: '', end: 6 }]).map(paraXml).join('');
  const bodyPr = `<a:bodyPr${attrs(cell.body?.attrs ?? {})}>${cell.body?.inner ?? ''}</a:bodyPr>`;
  const txBody =
    cell.without === 'body' ? '' : `<a:txBody>${bodyPr}<a:lstStyle/>${paras}</a:txBody>`;
  const { l, r, t, b } = cell.margins ?? {};
  const side = (value: number | undefined): string | undefined =>
    value === undefined ? undefined : emu(value);
  const tcPr = attrs({
    marL: side(l),
    marR: side(r),
    marT: side(t),
    marB: side(b),
    vert: cell.vert,
    anchor: cell.anchor,
    anchorCtr: cell.anchorCtr === undefined ? undefined : '1',
    horzOverflow: cell.horzOverflow,
  });
  return (
    `<a:tc${span}>${txBody}` +
    `<a:tcPr${tcPr}><a:solidFill><a:srgbClr val="${cellColor(row, col)}"/></a:solidFill></a:tcPr></a:tc>`
  );
}

/** The anchor of the spanning cell covering (row, col), or `null` where none does. */
export function anchorOf(probe: Probe, row: number, col: number): readonly [number, number] | null {
  for (const [key, cell] of Object.entries(probe.cells)) {
    if (cell.span === undefined) continue;
    const [r, c] = key.split(',').map(Number) as [number, number];
    if (row >= r && row < r + cell.span[0] && col >= c && col < c + cell.span[1]) return [r, c];
  }
  return null;
}

export function tableXml(probe: Probe): string {
  const rtl = probe.rtl === true ? '<a:tblPr rtl="1"/>' : '<a:tblPr/>';
  const grid = probe.cols.map((w) => `<a:gridCol w="${emu(w)}"/>`).join('');
  const rows = probe.rows
    .map(
      (h, row) =>
        `<a:tr h="${emu(h)}">${probe.cols.map((_, col) => cellXml(probe, row, col)).join('')}</a:tr>`,
    )
    .join('');
  return `<a:tbl>${rtl}<a:tblGrid>${grid}</a:tblGrid>${rows}</a:tbl>`;
}

export const sum = (values: readonly number[]): number => values.reduce((a, b) => a + b, 0);

/** The frame as written: the grid's own size at the origin unless the probe says otherwise. */
export const frameAsWritten = (probe: Probe): Transform =>
  probe.frame ?? { off: [ORIGIN, ORIGIN], ext: [sum(probe.cols), sum(probe.rows)] };

const pair = (
  tag: string,
  [x, y]: readonly [number, number],
  names: readonly [string, string],
): string => `<a:${tag} ${names[0]}="${emu(x)}" ${names[1]}="${emu(y)}"/>`;
const turnAttrs = (t: Transform): string =>
  attrs({
    rot: t.rot === undefined ? undefined : String(t.rot * 60000),
    flipH: t.flipH === true ? '1' : undefined,
    flipV: t.flipV === true ? '1' : undefined,
  });

/** The `p:graphicFrame`, inside whatever groups the probe puts it in. */
export function frameXml(probe: Probe): string {
  const frame = frameAsWritten(probe);
  let xml =
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="${probe.id}"/><p:cNvGraphicFramePr>` +
    `<a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>` +
    `<p:xfrm${turnAttrs(frame)}>${pair('off', frame.off, ['x', 'y'])}${pair('ext', frame.ext, ['cx', 'cy'])}</p:xfrm>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">${tableXml(probe)}` +
    `</a:graphicData></a:graphic></p:graphicFrame>`;
  [...(probe.groups ?? [])].reverse().forEach((g, i) => {
    xml =
      `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${String(10 + i)}" name="group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
      `<p:grpSpPr><a:xfrm${turnAttrs(g)}>${pair('off', g.off, ['x', 'y'])}${pair('ext', g.ext, ['cx', 'cy'])}` +
      `${pair('chOff', g.chOff, ['x', 'y'])}${pair('chExt', g.chExt, ['cx', 'cy'])}</a:xfrm></p:grpSpPr>${xml}</p:grpSp>`;
  });
  return xml;
}
