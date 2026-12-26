/**
 * Experiment C14 - what PowerPoint writes when one cell of a table is edited.
 *
 * Each probe is a table of three rows and columns in the default style, and one edit to one of its
 * positions. PowerPoint opens it, makes the edit and saves; `models.ts` says what each reading of the
 * edit would have left there.
 */

import { buildSheetPackage, IDENTITY_CLR_MAP, SCHEME_ONE } from '../../../lib/sheet-pptx.ts';
import type { Question } from './models.ts';

export const EMU_PER_POINT = 12700;
/** Medium Style 2 - Accent 1, whose bands give every cell a fill it does not write. */
const STYLE = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}';
const SIDE = 3;

/**
 * Text typed over a selection, or at a caret where `from` is `to`. Both count the cell's characters,
 * `\n` a paragraph's mark, `\v` a line break and a field one; a selection to `null` takes them all.
 */
export interface Typing {
  readonly kind: 'type';
  readonly from: number;
  readonly to: number | null;
  readonly text: string;
}

/** A colour given to the whole cell or to all its text, as `RRGGBB`. */
export interface Painting {
  readonly kind: 'fill' | 'colour';
  readonly hex: string;
}

export type Edit = Typing | Painting;

export interface Probe {
  readonly id: string;
  readonly asks: Question;
  /** The position edited, by row and column from zero. */
  readonly at: readonly [number, number];
  /** The markup of the positions that are not plain, by `row,col`; an empty one has no `a:tc`. */
  readonly cells: Readonly<Record<string, string>>;
  readonly edit: Edit;
}

/* -------------------------------------------------------------------------- */
/* markup                                                                     */
/* -------------------------------------------------------------------------- */

const rPr = (attrs = '', inner = '', tag = 'rPr'): string =>
  `<a:${tag} lang="en-US" sz="1200"${attrs}${inner === '' ? '/>' : `>${inner}</a:${tag}>`}`;
const solid = (hex: string, inner = ''): string =>
  `<a:solidFill><a:srgbClr val="${hex}"${inner === '' ? '/>' : `>${inner}</a:srgbClr>`}</a:solidFill>`;
const run = (text: string, props = rPr()): string => `<a:r>${props}<a:t>${text}</a:t></a:r>`;
const para = (inner: string, pPr = ''): string => `<a:p>${pPr}${inner}</a:p>`;
const body = (paragraphs: string, lstStyle = '<a:lstStyle/>'): string =>
  `<a:txBody><a:bodyPr/>${lstStyle}${paragraphs}</a:txBody>`;
const cell = (inner: string, tcPr = '<a:tcPr/>', attrs = ''): string =>
  `<a:tc${attrs}>${inner}${tcPr}</a:tc>`;
const said = (...paragraphs: readonly string[]): string => cell(body(paragraphs.join('')));
const painted = (inner: string, attrs = ''): string =>
  cell(body(para(run('own'))), `<a:tcPr${attrs}>${inner}</a:tcPr>`);

const RED = rPr(' b="1"', solid('C00000'));
const ITALIC = rPr(' i="1"');
const END = rPr(' b="1"', solid('0B62B0'), 'endParaRPr');
/** A link that needs no relationship: to the next slide. */
const LINK = rPr('', '<a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/>');
/** The same, taken by a pointer over it. */
const HOVER = LINK.replace('hlinkClick', 'hlinkMouseOver');
const CENTRED = '<a:pPr algn="ctr"/>';
const RIGHT = '<a:pPr algn="r"/>';
const BULLET = '<a:pPr marL="228600" indent="-228600"><a:buChar char="•"/></a:pPr>';
const BREAK = `<a:br>${rPr(' u="sng"')}</a:br>`;
const FIELD =
  '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">' +
  `${rPr(' b="1"')}<a:t>1</a:t></a:fld>`;

const OLD = said(para(run('old', RED)));
/** `bold italic`, its mark in a look of its own. */
const TWO_RUNS = said(para(run('bold ', RED) + run('italic', ITALIC) + END));
/** `first`, a mark, and `second`, whose mark has a look of its own. */
const TWO_PARAGRAPHS = said(
  para(run('first', RED), CENTRED),
  para(run('second', ITALIC) + END, RIGHT),
);
/** `a`, `bb` and `c`, a paragraph each and nothing about them alike. */
const THREE_PARAGRAPHS = said(
  para(run('a', RED), CENTRED),
  para(run('bb', ITALIC), RIGHT),
  para(run('c') + END, BULLET),
);
/** `one`, a line break and `two`, each in a look of its own. */
const TWO_LINES = said(para(run('one', RED) + BREAK + run('two', ITALIC)));
const NUMBERED = said(para(FIELD + run(' of 9', ITALIC)));
/** `see `, the link `here` and ` now`. */
const LINKED = said(para(run('see ') + run('here', LINK) + run(' now')));
const HOVERED = said(para(run('see ') + run('here', HOVER) + run(' now')));
const LINK_LAST = said(para(run('see ') + run('here', LINK)));
const LINK_IN_FIRST = said(para(run('see ') + run('here', LINK)), para(run('second')));
/** `ab`, a paragraph of nothing that says nothing of its mark, and `c`. */
const SILENT = said(para(run('ab', RED)), para('', RIGHT), para(run('c', ITALIC)));
const SILENT_FIRST = said(para(''), para(run('ab', RED)));
/** Two such after `ab`, whose mark has a look of its own. */
const SILENT_TWICE = said(para(run('ab', RED) + END), para(''), para(''));
/** A run of no text where the only text of a paragraph would be, and after some. */
const TEXTLESS = said(para(run('ab', RED)), para(run('', ITALIC), RIGHT), para(run('c')));
const TEXTLESS_LAST = said(para(run('ab', RED) + run('', ITALIC)), para('', RIGHT));
/** One after two texts of different looks. */
const SILENT_LAST = said(para(run('a', ITALIC)), para(run('bb', RED)), para('', RIGHT));
const LINES = ['lnL', 'lnR', 'lnT', 'lnB', 'lnTlToBr', 'lnBlToTr']
  .map((tag) => `<a:${tag} w="25400">${solid('2FA869')}</a:${tag}>`)
  .join('');

/** A two by two merge at the corner, its covered cells holding text PowerPoint never shows. */
const MERGED: Readonly<Record<string, string>> = {
  '0,0': cell(body(para(run('anchor', RED))), '<a:tcPr/>', ' rowSpan="2" gridSpan="2"'),
  '0,1': cell(body(para(run('covered'))), '<a:tcPr/>', ' rowSpan="2" hMerge="1"'),
  '1,0': cell(body(para(run('covered'))), '<a:tcPr/>', ' gridSpan="2" vMerge="1"'),
  '1,1': cell(body(para(run('covered'))), '<a:tcPr/>', ' hMerge="1" vMerge="1"'),
};
const NO_BODY: Readonly<Record<string, string>> = { '1,1': cell('') };
/** A row that writes one `a:tc` of its three. */
const SHORT: Readonly<Record<string, string>> = { '1,1': '', '1,2': '' };
const spanning = (text: string, attrs: string): string =>
  cell(body(para(run(text))), '<a:tcPr/>', attrs);
/** The same row under a cell two rows tall, and under one two columns wide as well. */
const SHORT_UNDER_TALL = { ...SHORT, '0,1': spanning('tall', ' rowSpan="2"') };
const SHORT_UNDER_BOTH = {
  ...SHORT,
  '0,1': spanning('both', ' rowSpan="2" gridSpan="2"'),
  '0,2': spanning('hidden', ' rowSpan="2" hMerge="1"'),
};
/** The same row, whose one cell says it is wider than the row goes. */
const SHORT_AND_WIDE = { ...SHORT, '1,0': spanning('wide', ' gridSpan="2"') };
/** A row of two cells whose first says it is three wide. */
const SHORT_BY_ONE = {
  '1,0': spanning('wide', ' gridSpan="3"'),
  '1,1': spanning('hidden', ' hMerge="1"'),
  '1,2': '',
};

const FILL: Edit = { kind: 'fill', hex: 'E8453C' };
const COLOUR: Edit = { kind: 'colour', hex: '2FA869' };
const over = (from: number, to: number, text: string): Edit => ({ kind: 'type', from, to, text });
const overAll = (text: string): Edit => ({ kind: 'type', from: 0, to: null, text });
const caret = (at: number, text: string): Edit => over(at, at, text);

/** One question's probes, each a cell at the middle of the table and an edit to it. */
const asking = (
  asks: Question,
  cells: readonly (readonly [id: string, markup: string, edit: Edit])[],
): readonly Probe[] =>
  cells.map(([id, markup, edit]) => ({ id, asks, at: [1, 1], cells: { '1,1': markup }, edit }));

export const PROBES: readonly Probe[] = [
  ...asking('over', [
    ['o-run', OLD, overAll('New words')],
    ['o-runs', TWO_RUNS, overAll('New words')],
    ['o-across-runs', TWO_RUNS, over(3, 7, 'X')],
    ['o-second-run', TWO_RUNS, over(5, 11, 'new')],
    ['o-field', said(para(FIELD + END)), overAll('New words')],
    ['o-field-run', NUMBERED, overAll('New words')],
    ['o-break-run', said(para(BREAK + run('after', ITALIC))), overAll('New words')],
    ['o-lines', TWO_LINES, over(3, 5, 'X')],
    ['o-paragraphs', TWO_PARAGRAPHS, overAll('One\nTwo')],
    ['o-more', TWO_PARAGRAPHS, overAll('One\nTwo\nThree')],
    ['o-fewer', TWO_PARAGRAPHS, overAll('Only')],
    ['o-signs', OLD, overAll('  two  spaces & <signs>\t“quoted”  ')],
    [
      'o-list',
      cell(
        body(para(run('old')), '<a:lstStyle><a:lvl1pPr><a:defRPr i="1"/></a:lvl1pPr></a:lstStyle>'),
      ),
      overAll('New words'),
    ],
  ]),
  ...asking('caret', [
    ['c-first', TWO_RUNS, caret(0, 'X')],
    ['c-middle', TWO_RUNS, caret(2, 'X')],
    ['c-between', TWO_RUNS, caret(5, 'X')],
    ['c-end', TWO_RUNS, caret(11, 'X')],
    ['c-second', TWO_PARAGRAPHS, caret(6, 'X')],
    ['c-after-break', TWO_LINES, caret(4, 'X')],
    ['c-before-break', TWO_LINES, caret(3, 'X')],
    ['c-after-field', NUMBERED, caret(1, 'X')],
    ['c-before-field', NUMBERED, caret(0, 'X')],
    ['c-empty', said(para(END)), caret(0, 'New words')],
    ['c-empty-centred', said(para(END, CENTRED)), caret(0, 'One\nTwo')],
    ['c-bare', said(para('')), caret(0, 'New words')],
    ['c-empty-second', said(para(run('first', RED)), para(END, RIGHT)), caret(6, 'X')],
  ]),
  ...asking('mark', [
    ['m-enter', TWO_PARAGRAPHS, caret(2, '\n')],
    ['m-enter-first', TWO_PARAGRAPHS, caret(5, '\n')],
    ['m-enter-start', TWO_PARAGRAPHS, caret(6, '\n')],
    ['m-enter-end', TWO_RUNS, caret(11, '\n')],
    ['m-after', said(para(run('one', RED), CENTRED)), caret(3, '\nTwo')],
    ['m-after-runs', TWO_RUNS, caret(11, '\nTwo\nThree')],
    ['m-bullet', said(para(run('one'), BULLET)), caret(3, '\nTwo')],
    ['m-across-lines', TWO_PARAGRAPHS, over(2, 9, 'X\nY')],
  ]),
  ...asking('joined', [
    ['j-join', TWO_PARAGRAPHS, over(5, 6, '')],
    ['j-last', TWO_PARAGRAPHS, over(5, 12, '')],
    ['j-first-whole', TWO_PARAGRAPHS, over(0, 6, '')],
    ['j-first-into', TWO_PARAGRAPHS, over(0, 9, '')],
    ['j-first-over-into', TWO_PARAGRAPHS, over(0, 9, 'X')],
    ['j-blank-first', said(para(END, CENTRED), para(run('b', ITALIC), RIGHT)), over(0, 1, '')],
    ['j-middle-whole', THREE_PARAGRAPHS, over(2, 5, '')],
    ['j-middle-back', THREE_PARAGRAPHS, over(1, 4, '')],
    ['j-middle-into', THREE_PARAGRAPHS, over(2, 6, '')],
    ['j-blank-above', said(para(run('a', RED), CENTRED), para(END, RIGHT)), over(1, 2, '')],
    ['j-across', TWO_PARAGRAPHS, over(2, 9, 'X')],
  ]),
  ...asking('blank', [
    ['b-run', OLD, overAll('')],
    ['b-end', TWO_RUNS, overAll('')],
    ['b-pPr', said(para(run('old', RED), CENTRED)), overAll('')],
    ['b-all', TWO_PARAGRAPHS, overAll('')],
    ['b-first', TWO_PARAGRAPHS, over(0, 5, '')],
    ['b-second', TWO_PARAGRAPHS, over(6, 12, '')],
    ['b-between', OLD, caret(3, '\n\nThree')],
    ['b-break-end', OLD, caret(3, '\v')],
    ['b-break-start', OLD, caret(0, '\v')],
    ['b-breaks', OLD, caret(2, '\v\v')],
  ]),
  ...asking('link', [
    ['h-whole', LINKED, over(4, 8, 'X')],
    ['h-over', LINKED, over(2, 10, 'X')],
    ['h-start', LINKED, over(4, 6, 'X')],
    ['h-middle', LINKED, over(5, 7, 'X')],
    ['h-inside', LINKED, caret(6, 'X')],
    ['h-after', LINKED, caret(8, 'X')],
    ['h-before', LINKED, caret(4, 'X')],
    ['h-only', said(para(run('here', LINK))), overAll('X')],
    ['h-last', LINK_LAST, caret(8, 'X')],
    ['h-last-enter', LINK_LAST, caret(8, '\nTwo')],
    ['h-last-over', LINK_LAST, over(6, 8, 'X')],
    ['h-last-whole', LINK_LAST, over(4, 8, 'X')],
    ['h-before-break', said(para(run('here', LINK) + BREAK + run('two'))), caret(4, 'X')],
    ['h-end-of-first', LINK_IN_FIRST, caret(8, 'X')],
    ['h-end-of-first-enter', LINK_IN_FIRST, caret(8, '\nTwo')],
    ['h-start-of-text', said(para(run('here', LINK) + run(' now'))), caret(0, 'X')],
    ['h-hover-inside', HOVERED, caret(6, 'X')],
    ['h-hover-after', HOVERED, caret(8, 'X')],
    ['h-hover-over', HOVERED, over(2, 10, 'X')],
    ['h-hover-end', HOVERED, over(6, 8, 'X')],
  ]),
  ...asking('fill', [
    ['f-style', said(para(run('styled'))), FILL],
    ['f-noProps', cell(body(para(run('bare'))), ''), FILL],
    ['f-solid', painted(solid('FFC000')), FILL],
    ['f-alpha', painted(solid('FFC000', '<a:alpha val="40000"/>')), FILL],
    [
      'f-scheme',
      painted(
        '<a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/><a:alpha val="40000"/>' +
          '</a:schemeClr></a:solidFill>',
      ),
      FILL,
    ],
    ['f-noFill', painted('<a:noFill/>'), FILL],
    [
      'f-gradient',
      painted(
        '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FFC000"/></a:gs>' +
          '<a:gs pos="100000"><a:srgbClr val="4472C4"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>',
      ),
      FILL,
    ],
    [
      'f-pattern',
      painted(
        '<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="FFC000"/></a:fgClr>' +
          '<a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>',
      ),
      FILL,
    ],
    ['f-lines', painted(LINES, ' marL="45720" anchor="ctr"'), FILL],
  ]),
  ...asking('colour', [
    ['k-runs', TWO_RUNS, COLOUR],
    ['k-bare', said(para(run('bare', ''))), COLOUR],
    ['k-paragraphs', TWO_PARAGRAPHS, COLOUR],
    ['k-lines', TWO_LINES, COLOUR],
    ['k-field', said(para(FIELD)), COLOUR],
    ['k-empty', said(para('')), COLOUR],
    ['k-end', said(para(END)), COLOUR],
  ]),
  ...asking('silent', [
    ['n-type', SILENT, caret(3, 'X')],
    ['n-type-own-mark', SILENT_TWICE, caret(3, 'X')],
    ['n-type-second', SILENT_TWICE, caret(4, 'X')],
    ['n-type-break', said(para(run('ab', RED) + BREAK), para('')), caret(4, 'X')],
    ['n-type-field', said(para(FIELD), para('')), caret(2, 'X')],
    ['n-type-link', said(para(run('ab', LINK)), para('')), caret(3, 'X')],
    ['n-type-first', SILENT_FIRST, caret(0, 'X')],
    ['n-type-after-first', said(para(''), para('')), caret(1, 'X')],
    ['n-enter', SILENT, caret(3, '\n')],
    ['n-enter-before', SILENT, caret(2, '\n')],
    ['n-enter-first', SILENT_FIRST, caret(0, '\n')],
    ['n-after', SILENT, caret(4, 'X')],
    ['n-before', SILENT, over(0, 2, 'X')],
    ['n-before-both', SILENT_LAST, over(0, 4, 'X')],
    ['n-join', SILENT, over(2, 3, '')],
    ['n-join-next', SILENT, over(3, 4, '')],
    ['n-first-gone', SILENT, over(0, 3, '')],
    ['n-middle-gone', SILENT_LAST, over(2, 5, '')],
    ['n-emptied-before', SILENT_LAST, over(2, 4, '')],
    ['n-colour', SILENT, COLOUR],
    ['n-colour-first', SILENT_FIRST, COLOUR],
    ['n-colour-twice', SILENT_TWICE, COLOUR],
  ]),
  ...asking('textless', [
    ['e-type', TEXTLESS, caret(3, 'X')],
    ['e-type-only', said(para(run('', ITALIC))), caret(0, 'X')],
    ['e-type-after', TEXTLESS_LAST, caret(3, 'X')],
    ['e-type-end', TEXTLESS_LAST, caret(2, 'X')],
    ['e-enter', TEXTLESS, caret(3, '\n')],
    ['e-enter-after', TEXTLESS_LAST, caret(2, '\n')],
    ['e-next', TEXTLESS, caret(4, 'X')],
    ['e-colour', TEXTLESS, COLOUR],
    ['e-colour-only', said(para(run('', ITALIC))), COLOUR],
  ]),
  { id: 'v-type', asks: 'covered', at: [1, 1], cells: MERGED, edit: overAll('New words') },
  { id: 'v-anchor', asks: 'covered', at: [0, 0], cells: MERGED, edit: overAll('New words') },
  { id: 'v-fill', asks: 'covered', at: [1, 0], cells: MERGED, edit: FILL },
  { id: 'v-colour', asks: 'covered', at: [0, 1], cells: MERGED, edit: COLOUR },
  { id: 'x-body', asks: 'missing', at: [1, 1], cells: NO_BODY, edit: caret(0, 'New words') },
  { id: 'x-body-colour', asks: 'missing', at: [1, 1], cells: NO_BODY, edit: COLOUR },
  { id: 'x-cell', asks: 'missing', at: [1, 2], cells: SHORT, edit: caret(0, 'New words') },
  { id: 'x-cell-fill', asks: 'missing', at: [1, 1], cells: SHORT, edit: FILL },
  { id: 's-under', asks: 'short', at: [1, 2], cells: SHORT_UNDER_TALL, edit: caret(0, 'X') },
  { id: 's-covered', asks: 'short', at: [1, 1], cells: SHORT_UNDER_TALL, edit: caret(0, 'X') },
  { id: 's-under-both', asks: 'short', at: [1, 0], cells: SHORT_UNDER_BOTH, edit: FILL },
  { id: 's-covered-both', asks: 'short', at: [1, 2], cells: SHORT_UNDER_BOTH, edit: caret(0, 'X') },
  { id: 's-wide', asks: 'short', at: [1, 2], cells: SHORT_AND_WIDE, edit: caret(0, 'X') },
  { id: 's-wide-beside', asks: 'short', at: [1, 1], cells: SHORT_AND_WIDE, edit: FILL },
  { id: 's-by-one', asks: 'short', at: [1, 2], cells: SHORT_BY_ONE, edit: caret(0, 'X') },
];

const BACKGROUND =
  '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>';

/** A deck of one graphic frame to a slide. */
export const deckOf = (frames: readonly string[]): Uint8Array =>
  buildSheetPackage({
    themes: [{ scheme: SCHEME_ONE, rgbDarkLight: true, majorLatin: 'Arial', minorLatin: 'Arial' }],
    masters: [{ theme: 0, clrMap: IDENTITY_CLR_MAP, bg: BACKGROUND }],
    layouts: [{ master: 0, type: 'blank', name: 'Blank' }],
    slides: frames.map((frame) => ({ layout: 0, shapes: [frame] })),
  });

/** The graphic frame of a probe's table, at (72, 72) with columns of 144 points and rows of 36. */
export function frameXml({ id, cells }: Pick<Probe, 'id' | 'cells'>): string {
  const [w, h] = [144 * EMU_PER_POINT, 36 * EMU_PER_POINT];
  const places = Array.from({ length: SIDE }, (_, at) => at);
  const rows = places.map((row) => {
    const tcs = places.map(
      (col) =>
        cells[`${String(row)},${String(col)}`] ?? said(para(run(`r${String(row)}c${String(col)}`))),
    );
    return `<a:tr h="${String(h)}">${tcs.join('')}</a:tr>`;
  });
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="${id}"/><p:cNvGraphicFramePr>` +
    '<a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>' +
    `<p:xfrm><a:off x="${String(72 * EMU_PER_POINT)}" y="${String(72 * EMU_PER_POINT)}"/>` +
    `<a:ext cx="${String(SIDE * w)}" cy="${String(SIDE * h)}"/></p:xfrm><a:graphic>` +
    '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>' +
    `<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>${STYLE}</a:tableStyleId></a:tblPr>` +
    `<a:tblGrid>${`<a:gridCol w="${String(w)}"/>`.repeat(SIDE)}</a:tblGrid>${rows.join('')}` +
    '</a:tbl></a:graphicData></a:graphic></p:graphicFrame>'
  );
}
