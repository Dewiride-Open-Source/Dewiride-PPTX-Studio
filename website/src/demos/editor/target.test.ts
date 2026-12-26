/** What a click or a key picks on a slide, and how what is picked looks: a shape, or a table's cell. */

import assert from 'node:assert/strict';
import { describe, it } from 'node:test';

import { createTextEngine } from '@pptx-studio/render-svg';

import {
  cellAfter,
  cellBeside,
  cellFrame,
  cellUnder,
  fillOf,
  fillRefused,
  nameOf,
  placeOf,
  resolvedLook,
  samePlace,
  settingOf,
  targetAt,
  textColourOf,
  textRefused,
  type Target,
} from './target.ts';
import {
  ACCENT,
  box,
  cell,
  frame,
  group,
  named,
  opened,
  openedOn,
  run,
  table,
  text,
} from './testing/slide.ts';

const engine = createTextEngine({ cssFamilyFor: ({ family, sz }) => `${family} at ${String(sz)}` });

const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const solid = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const GRADIENT =
  '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>' +
  '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst><a:lin ang="0"/></a:gradFill>';
const p = (inner: string, props = ''): string => `<a:p>${props}${inner}</a:p>`;

/** Three by three, the first two cells of the second row one. */
const ROWS = [
  ['a', 'b', 'c'].map((one) => cell(p(run(one)))).join(''),
  cell(p(run('d')), '<a:tcPr/>', ' gridSpan="2"') +
    cell('<a:p/>', '<a:tcPr/>', ' hMerge="1"') +
    cell(p(run('e'))),
  ['f', 'g', 'h'].map((one) => cell(p(run(one)))).join(''),
];

/** The table with id 3 on a slide, its cells found by the letter in them. */
function lettered(props = '') {
  const placed = opened(table(3, ROWS, props)).find(3);
  const letterOf = (one: Target['cell']): string => {
    const first = one?.cell?.text?.paragraphs[0]?.content[0];
    return first?.kind === 'run' ? first.text : 'none';
  };
  const at = (letter: string): Target => ({
    placed,
    cell: placed.table!.cells.find((one) => letterOf(one) === letter) ?? null,
  });
  return { placed, letterOf, at };
}

describe('a place', () => {
  const { placed, sheet } = opened(text(2, 'Note', '<a:p/>'), table(3, ROWS));
  const at = (id: number, where: { row: number; col: number } | null) =>
    targetAt(placed(), sheet(), { id, cell: where });

  it('is found on its slide, and is the one it was found by', () => {
    for (const place of [
      { id: 2, cell: null },
      { id: 3, cell: null },
      { id: 3, cell: { row: 1, col: 2 } },
      { id: 3, cell: { row: 2, col: 1 } },
    ]) {
      assert.deepEqual(placeOf(at(place.id, place.cell)!), place);
    }
  });

  it("is the table's where its cell is gone, and nothing where its shape is", () => {
    for (const gone of [
      { row: 3, col: 0 },
      { row: 0, col: 3 },
      { row: 1, col: 1 },
    ]) {
      assert.deepEqual(placeOf(at(3, gone)!), { id: 3, cell: null });
    }
    assert.equal(at(9, null), null);
    assert.equal(targetAt(placed(), sheet().parent!, { id: 2, cell: null }), null);
  });

  it('is another one in another shape, another cell, or none', () => {
    const a = { id: 3, cell: { row: 1, col: 2 } };
    assert.ok(samePlace(null, null));
    assert.ok(samePlace(a, { id: 3, cell: { row: 1, col: 2 } }));
    assert.ok(samePlace({ id: 3, cell: null }, { id: 3, cell: null }));
    for (const other of [
      null,
      { id: 4, cell: { row: 1, col: 2 } },
      { id: 3, cell: { row: 1, col: 1 } },
      { id: 3, cell: { row: 2, col: 2 } },
      { id: 3, cell: null },
    ]) {
      assert.equal(samePlace(a, other), false);
      assert.equal(samePlace(other, a), false);
    }
  });

  it('is named by its shape, a cell by its row and column as one counts them', () => {
    assert.equal(nameOf(at(2, null)!), 'Note');
    assert.equal(nameOf(at(3, { row: 1, col: 2 })!), 'row 2, column 3 of Table');
    const { find } = opened(text(5, '', '<a:p/>'));
    assert.equal(nameOf({ placed: find(5), cell: null }), 'shape #5');
  });
});

describe('a cell', () => {
  it('is under every point of its own box, and no cell is outside the table', () => {
    const { placed, at, letterOf } = lettered();
    for (const letter of 'abcdefgh') {
      const { x, y, cx, cy, rot, flipH, flipV } = cellFrame(placed, at(letter).cell!);
      assert.deepEqual([rot, flipH, flipV], [0, false, false]);
      for (const [px, py] of [
        [x + 1, y + 1],
        [x + cx - 1, y + cy - 1],
      ] as const) {
        assert.equal(letterOf(cellUnder(placed, px, py)), letter);
      }
    }
    const { x, y } = placed.frame;
    assert.equal(cellUnder(placed, x - 1, y + 1), null);
    assert.equal(cellUnder(placed, x + 1, y - 1), null);
    assert.equal(cellUnder(opened(text(2, 'Note', '<a:p/>')).find(2), 200, 300), null);
  });

  it('is read after the one before it, row by row, and the first after none', () => {
    const { placed, at, letterOf } = lettered();
    const letters = [...'abcdefgh'];
    for (const [i, letter] of letters.entries()) {
      assert.equal(letterOf(cellAfter(at(letter), 1)), letters[i + 1] ?? 'none');
      assert.equal(letterOf(cellAfter(at(letter), -1)), letters[i - 1] ?? 'none');
    }
    assert.equal(letterOf(cellAfter({ placed, cell: null }, 1)), 'a');
    assert.equal(cellAfter({ placed: opened(text(2, 'Note', null)).find(2), cell: null }, 1), null);
  });

  it('is beside another as they are drawn, whichever way the table reads', () => {
    const around = (props: string, letter: string): string => {
      const { at, letterOf } = lettered(props);
      const beside = (dx: number, dy: number): string => letterOf(cellBeside(at(letter), dx, dy));
      return [beside(-1, 0), beside(1, 0), beside(0, -1), beside(0, 1)].join(' ');
    };
    assert.equal(around('', 'a'), 'none b none d');
    assert.equal(around('', 'd'), 'none e a f');
    assert.equal(around('', 'e'), 'd none c h');
    assert.equal(around('', 'h'), 'g none e none');
    assert.equal(around('<a:tblPr rtl="1"/>', 'a'), 'b none none d');
    assert.equal(around('<a:tblPr rtl="1"/>', 'e'), 'none d c h');
    const { placed } = lettered();
    assert.equal(cellBeside({ placed, cell: null }, 1, 0), null);
  });
});

describe('what is refused', () => {
  const chart = frame(6, 'Chart', 'urn:example:chart', '');
  const picture =
    '<p:pic><p:nvPicPr><p:cNvPr id="7" name="Picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>' +
    `<p:blipFill><a:blip xmlns:r="${NS_R}" r:embed="rId9"/></p:blipFill><p:spPr><a:xfrm>${box(0, 0, 9, 9)}</a:xfrm></p:spPr></p:pic>`;
  const { find } = opened(
    text(2, 'Note', '<a:p/>'),
    text(4, 'Plain', null),
    table(3, ['<a:tc/>'.repeat(3)]),
    group(5, '', box(0, 0, 9, 9), '', ''),
    chart,
    picture,
    `<p:contentPart xmlns:r="${NS_R}" r:id="rId9">${named('ContentPart', 8, 'Ink')}</p:contentPart>`,
  );
  const shape = (id: number): Target => ({ placed: find(id), cell: null });
  const inTable: Target = { placed: find(3), cell: find(3).table!.cells[0]! };

  it('is a text for a shape without one, and for a table while no cell of it is picked', () => {
    assert.equal(textRefused(shape(2)), null);
    assert.equal(textRefused(inTable), null);
    assert.equal(textRefused(shape(4)), 'This shape holds no text');
    assert.equal(textRefused(shape(3)), 'Pick a cell to type in it');
  });

  it('is a fill for what has none of its own, and why is said', () => {
    assert.equal(fillRefused(shape(2)), null);
    assert.equal(fillRefused(inTable), null);
    assert.equal(fillRefused(shape(3)), 'Pick a cell to fill it');
    assert.match(fillRefused(shape(5))!, /^A group has no colour/);
    assert.match(fillRefused(shape(6))!, /^Charts and diagrams/);
    assert.match(fillRefused(shape(7))!, /^A picture/);
    assert.match(fillRefused(shape(8))!, /^Ink is preserved/);
  });
});

/** Medium Style 2 - Accent 1, the one PowerPoint gives a new table. */
const STYLED =
  '<a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}' +
  '</a:tableStyleId></a:tblPr>';

describe('the colour a target has', () => {
  const colourOf = (fill: string): string | null =>
    fillOf({ placed: opened(text(2, 'Note', '<a:p/>', { fill })).find(2), cell: null });

  it("is a shape's where that is one solid colour", () => {
    assert.equal(colourOf(solid('12AB9F')), '#12AB9F');
    assert.equal(colourOf(GRADIENT), null);
    assert.equal(colourOf('<a:noFill/>'), null);
  });

  it("is a cell's own, or the one its table's style gives it", () => {
    const row = (...fills: readonly string[]): string =>
      fills.map((fill) => cell('<a:p/>', `<a:tcPr>${fill}</a:tcPr>`)).join('');
    const own = row(solid('12AB9F'), GRADIENT, '<a:noFill/>');
    const cells = (props: string, rows: readonly string[]): (string | null)[] => {
      const placed = opened(table(3, rows, props)).find(3);
      return placed.table!.cells.map((one) => fillOf({ placed, cell: one }));
    };
    assert.deepEqual(cells('', [own]), ['#12AB9F', null, null]);
    assert.deepEqual(cells('', [row('', '', '')]), [null, null, null]);
    const plain = row('', '', '');
    assert.deepEqual(
      cells(STYLED, [plain, plain, plain]).filter((_, i) => i % 3 === 0),
      [`#${ACCENT}`, '#CFD5EA', '#E9EBF5'],
    );
    // A style of the file's own can take a fill of the theme's, in a colour it names.
    const themed =
      '<a:tblPr><a:tableStyle styleId="{00000000-0000-0000-0000-00000000E0A1}" styleName="Themed">' +
      '<a:wholeTbl><a:tcTxStyle/><a:tcStyle><a:tcBdr/><a:fillRef idx="1"><a:schemeClr val="accent1"/>' +
      '</a:fillRef></a:tcStyle></a:wholeTbl></a:tableStyle></a:tblPr>';
    assert.equal(cells(themed, [plain])[0], `#${ACCENT}`);
  });
});

describe('the look of a text', () => {
  const themed = '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>';
  const target = (paragraphs: string, background = ''): Target => ({
    placed: openedOn(background, text(2, 'Note', paragraphs)).find(2),
    cell: null,
  });
  const colour = (paragraphs: string): string | null => textColourOf(target(paragraphs), engine);

  it('is that of its first character, or of its mark where it has none', () => {
    const [red, blue] = [solid('FF0000'), solid('0000FF')];
    assert.equal(colour(p(run('x', '', red) + run('y', '', blue))), '#FF0000');
    assert.equal(colour(p(run('', '', red) + run('y', '', blue))), '#0000FF');
    assert.equal(colour(p(`<a:br><a:rPr>${red}</a:rPr></a:br>${run('y', '', blue)}`)), '#0000FF');
    assert.equal(colour(p(`<a:endParaRPr>${blue}</a:endParaRPr>`)), '#0000FF');
    assert.equal(colour(p(run('x', '', GRADIENT))), null);
    assert.equal(colour(p(run('x', '', themed))), `#${ACCENT}`);
  });

  it('is a face, a size, a weight and a slant', () => {
    const face = '<a:latin typeface="Georgia"/>';
    const look = (attributes: string): object => {
      const { fill, ...font } = resolvedLook(target(p(run('x', attributes, face))), engine);
      assert.match(fill, /^#[0-9A-F]{6}$/);
      return font;
    };
    assert.deepEqual(look(' sz="2350" b="1"'), {
      fontFamily: 'Georgia at 2350',
      fontSize: 23.5,
      fontWeight: 'bold',
      fontStyle: 'normal',
    });
    assert.deepEqual(look(' sz="900" i="1"'), {
      fontFamily: 'Georgia at 900',
      fontSize: 9,
      fontWeight: 'normal',
      fontStyle: 'italic',
    });
  });

  it('is dark on a light slide and light on a dark one where it is no single colour', () => {
    const on = (hex: string): string => {
      const background = `<p:bg><p:bgPr>${solid(hex)}<a:effectLst/></p:bgPr></p:bg>`;
      return resolvedLook(target(p(run('x', '', GRADIENT)), background), engine).fill;
    };
    // Each colour counts by how light the eye finds it, and the middle is at 0.55.
    for (const light of ['00FF00', 'FFFFFF', '8D8D8D', 'FF8000', '00C040']) {
      assert.equal(on(light), '#111111', light);
    }
    for (const dark of ['FF0000', '0000FF', '8C8C8C', 'FF00FF', '000000']) {
      assert.equal(on(dark), '#FFFFFF', dark);
    }
  });

  it("is a cell's own, over what its table's style says", () => {
    const own = `${cell(p(run('x', ' b="0"', solid('12AB9F'))))}${cell('<a:p/>').repeat(2)}`;
    const plain = cell('<a:p/>').repeat(3);
    const placed = opened(table(3, [plain, plain, own], STYLED)).find(3);
    const looks = placed.table!.cells.map((one) => resolvedLook({ placed, cell: one }, engine));
    assert.deepEqual(
      [looks[0], looks[3], looks[6]].map((look) => [look?.fontWeight, look?.fill]),
      [
        ['bold', '#FFFFFF'],
        ['normal', '#000000'],
        ['normal', '#12AB9F'],
      ],
    );
  });
});

describe('where a text is set', () => {
  const PLAIN = {
    textAlign: 'left',
    marginLeft: '0px',
    textIndent: '0px',
    lineHeight: '1.2em',
    paddingTop: '0px',
  };
  const shape = (body: string, paragraphs = '<a:p/>'): Target => ({
    placed: opened(text(2, 'Note', paragraphs, { body: `<a:bodyPr ${body}/>` })).find(2),
    cell: null,
  });
  const inCell = (props: string, rest = cell('<a:p/>', `<a:tcPr ${props}/>`)): Target => {
    const placed = opened(table(3, [rest + cell('<a:p/>').repeat(2)])).find(3);
    return { placed, cell: placed.table!.cells[0]! };
  };

  it('is the top, the middle or the bottom, a justified one with the bottom', () => {
    for (const make of [shape, inCell]) {
      const at = (written: string): string => settingOf(make(written), engine).anchor;
      assert.deepEqual(
        ['', 'anchor="t"', 'anchor="ctr"', 'anchor="b"', 'anchor="just"', 'anchor="dist"'].map(at),
        ['t', 't', 'ctr', 'b', 'b', 'b'],
      );
      assert.equal(settingOf(make(''), engine).centred, false);
      assert.equal(settingOf(make('anchorCtr="1"'), engine).centred, true);
    }
  });

  it('is by paragraph: its alignment, its indents and its spacing', () => {
    const looks = (...props: readonly string[]) =>
      settingOf(shape('', props.map((one) => p(run('x'), one)).join('')), engine).paragraphs;
    const spaced = (before: string, line: string): string =>
      `<a:pPr marL="25400" indent="-12700"><a:lnSpc>${line}</a:lnSpc><a:spcBef>${before}</a:spcBef>` +
      '</a:pPr>';
    const points = '<a:spcPts val="1250"/>';
    const share = '<a:spcPct val="50000"/>';
    const set = { textAlign: 'left', marginLeft: '2px', textIndent: '-1px' };
    assert.deepEqual(looks(spaced(points, share), spaced(points, share), spaced(share, points)), [
      { ...set, lineHeight: '0.6em', paddingTop: '0px' },
      { ...set, lineHeight: '0.6em', paddingTop: '12.5px' },
      { ...set, lineHeight: '12.5px', paddingTop: '0.6em' },
    ]);
    assert.deepEqual(looks('', ''), [PLAIN, PLAIN]);
    // What hangs to the left of a bulleted paragraph is its bullet.
    const listed = (indent: string, bullet: string): string =>
      `<a:pPr marL="25400" indent="${indent}">${bullet}</a:pPr>`;
    const bullet = '<a:buChar char="•"/>';
    assert.deepEqual(
      looks(listed('-12700', bullet), listed('12700', bullet), listed('-12700', '<a:buNone/>')).map(
        (look) => look.textIndent,
      ),
      ['0px', '1px', '-1px'],
    );
    const aligned = ['l', 'ctr', 'r', 'just', 'justLow', 'dist', 'thaiDist'];
    assert.deepEqual(
      looks(...aligned.map((algn) => `<a:pPr algn="${algn}"/>`)).map((look) => look.textAlign),
      ['left', 'center', 'right', 'justify', 'justify', 'justify', 'justify'],
    );
  });

  it('is one blank paragraph where a cell has no text yet', () => {
    assert.deepEqual(settingOf(inCell('', '<a:tc/>'), engine).paragraphs, [PLAIN]);
    assert.equal(textColourOf(inCell('', '<a:tc/>'), engine), '#000000');
  });
});
