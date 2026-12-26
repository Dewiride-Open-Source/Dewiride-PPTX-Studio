/** Moves, colours and copies in markup that no slide of the site has. */

import assert from 'node:assert/strict';
import { describe, it } from 'node:test';

import { parseSheet } from '@pptx-studio/model';
import {
  applyEdits,
  childElements,
  parseXmlString,
  serializeXmlString,
  type XElement,
} from '@pptx-studio/xml';

import { planInCell } from './cell.ts';
import { NS_A, NS_P, graphicKind } from './locate.ts';
import { planRecolour, planRecolourText } from './paint.ts';
import { NotEditable, applyAll, cloneOf, type Plan } from './plan.ts';
import { planDelete, planMove } from './shape.ts';
import { planRetext } from './text.ts';

const PREFIXES = `xmlns:p="${NS_P}" xmlns:a="${NS_A}"`;

/** What a plan makes of an element's insides, once undoing it is known to leave them as they were. */
function made(
  local: string,
  inner: string,
  plan: (element: XElement) => Plan,
  prefixes = PREFIXES,
): string {
  const written = (inside: string): string => `<${local} ${prefixes}>${inside}</${local}>`;
  const document = parseXmlString(written(inner));
  const undo = applyAll(plan(document.root));
  const now = serializeXmlString(document);
  applyEdits(undo);
  assert.equal(serializeXmlString(document), written(inner));
  return now.slice(written('').length - `</${local}>`.length, -`</${local}>`.length);
}

const refused = (local: string, inner: string, plan: (element: XElement) => Plan, why: RegExp) => {
  const { root } = parseXmlString(`<${local} ${PREFIXES}>${inner}</${local}>`);
  assert.throws(
    () => applyAll(plan(root)),
    (error) => error instanceof NotEditable && why.test(error.message),
  );
};

describe('a move', () => {
  const FRAME = { x: 100.4, y: 200.6, cx: 300.4, cy: 400.6, rot: 0, flipH: false, flipV: false };
  const by = (frame: Partial<typeof FRAME>) => (shape: XElement) =>
    planMove(shape, { ...FRAME, ...frame }, 10, -20);
  const REST = '<a:prstGeom prst="rect"/>';
  const placed = (attributes = ''): string =>
    `<a:xfrm${attributes}><a:off x="110" y="181"/><a:ext cx="300" cy="401"/></a:xfrm>`;

  it('gives a shape without a place all of the one it is drawn at', () => {
    for (const [frame, attributes] of [
      [{}, ''],
      [{ rot: 10.00001 }, ' rot="600001"'],
      [{ flipH: true }, ' flipH="1"'],
      [{ flipV: true }, ' flipV="1"'],
      [{ rot: 90, flipH: true, flipV: true }, ' rot="5400000" flipH="1" flipV="1"'],
    ] as const) {
      assert.equal(
        made('p:sp', `<p:spPr>${REST}</p:spPr>`, by(frame)),
        `<p:spPr>${placed(attributes)}${REST}</p:spPr>`,
      );
    }
    assert.equal(made('p:grpSp', '<p:grpSpPr/>', by({})), `<p:grpSpPr>${placed()}</p:grpSpPr>`);
  });

  it("goes on from a shape's own place, or a table's frame's", () => {
    const at = (x: number, y: number): string => `<a:off x="${String(x)}" y="${String(y)}"/>`;
    assert.equal(
      made('p:graphicFrame', `<p:xfrm>${at(1, 2)}</p:xfrm>`, by({})),
      `<p:xfrm>${at(11, -18)}</p:xfrm>`,
    );
    assert.equal(
      made('p:sp', `<p:spPr><a:xfrm rot="60000"/></p:spPr>`, by({})),
      `<p:spPr><a:xfrm rot="60000">${at(110, 181)}</a:xfrm></p:spPr>`,
    );
  });

  it('is written in whatever prefix DrawingML has there, or in none', () => {
    assert.equal(
      made('p:sp', '<p:spPr/>', by({}), `xmlns:p="${NS_P}" xmlns="${NS_A}"`),
      `<p:spPr>${placed().replaceAll('a:', '')}</p:spPr>`,
    );
    const { root } = parseXmlString(`<p:sp xmlns:p="${NS_P}"><p:spPr/></p:sp>`);
    assert.throws(() => applyAll(by({})(root)), /binds no prefix for DrawingML/);
  });

  it('is refused for a frame that is nowhere, and a drawing is not deleted', () => {
    refused('p:graphicFrame', '', by({}), /declares no transform to move/);
    refused('p:spTree', '', planDelete, /has no parent/);
  });
});

describe('a colour', () => {
  const red = (shape: XElement): Plan => planRecolour(shape, '#ff0000');
  const solid = (inner = '', value = 'FF0000'): string => {
    const color = inner === '' ? '/>' : `>${inner}</a:srgbClr>`;
    return `<a:solidFill><a:srgbClr val="${value}"${color}</a:solidFill>`;
  };

  it('takes the place of a fill of any kind', () => {
    for (const fill of [
      '',
      '<a:noFill/>',
      '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>',
      '<a:gradFill/>',
      '<a:blipFill/>',
      '<a:pattFill prst="pct5"/>',
      '<a:grpFill/>',
    ]) {
      assert.equal(
        made('p:sp', `<p:spPr><a:prstGeom prst="rect"/>${fill}<a:ln/></p:spPr>`, red),
        `<p:spPr><a:prstGeom prst="rect"/>${solid()}<a:ln/></p:spPr>`,
      );
    }
  });

  it('is written alone where a plain one is there, and keeps no more of another than its alpha', () => {
    const alpha = '<a:alpha val="50000"/>';
    const noted = (color: string): string =>
      color.replace('<a:srgbClr', '<!-- its colour --><a:srgbClr');
    assert.equal(
      made('p:sp', `<p:spPr>${noted(solid(alpha, '00FF00'))}</p:spPr>`, red),
      `<p:spPr>${noted(solid(alpha))}</p:spPr>`,
    );
    assert.equal(
      made('p:sp', `<p:spPr>${solid(`<a:lumMod val="50000"/>${alpha}`, '00FF00')}</p:spPr>`, red),
      `<p:spPr>${solid(alpha)}</p:spPr>`,
    );
    assert.equal(
      made(
        'p:sp',
        `<p:spPr>${noted(solid('', '00FF00')).replaceAll('srgbClr', 'sysClr')}</p:spPr>`,
        red,
      ),
      `<p:spPr>${solid()}</p:spPr>`,
    );
  });

  it("is a connector's line's, written where it has none", () => {
    assert.equal(
      made('p:cxnSp', '<p:spPr><a:noFill/></p:spPr>', red),
      `<p:spPr><a:noFill/><a:ln>${solid()}</a:ln></p:spPr>`,
    );
  });

  it('is refused for a group, a picture and a chart, each for its own reason', () => {
    refused('p:grpSp', '<p:grpSpPr/>', red, /^A group has no colour of its own/);
    refused('p:pic', '<p:spPr/>', red, /^A picture keeps its image/);
    refused('p:graphicFrame', '<p:xfrm/>', red, /^A chart or a diagram is preserved/);
  });

  it('of a text is written once for each run and mark, in the properties they have', () => {
    const text = (inner: string): string => `<p:txBody><a:bodyPr/>${inner}</p:txBody>`;
    const paragraphs = (colour: string): string => {
      const props = (name: string, look: string): string =>
        colour === '' ? `<a:${name}${look}/>` : `<a:${name}${look}>${colour}</a:${name}>`;
      const run = `<a:r>${props('rPr', ' b="1"')}<a:t>x</a:t></a:r>`;
      return `<a:p>${run}</a:p><a:p>${props('endParaRPr', ' lang="de"')}</a:p>`;
    };
    const painted = (shape: XElement): Plan => planRecolourText(shape, '#ff0000');
    assert.equal(made('p:sp', text(paragraphs('')), painted), text(paragraphs(solid())));
    const blank = (look: string): string => text(`<a:p><a:endParaRPr${look}</a:p>`);
    assert.equal(
      made('p:sp', blank(' lang="de"/>'), painted),
      blank(` lang="de">${solid()}</a:endParaRPr>`),
    );
    refused('p:sp', text(''), painted, /no paragraph to colour/);
    refused('p:sp', '<p:spPr/>', painted, /holds no text/);
  });
});

describe('a row that ends early', () => {
  it('has the span at its end cut, and not what a cell under that span says of itself', () => {
    const blank = '<a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/>';
    const frame = (cells: string): string =>
      `<p:sld ${PREFIXES}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/>` +
      '<p:nvPr/></p:nvGrpSpPr><p:grpSpPr/><p:graphicFrame><p:nvGraphicFramePr>' +
      '<p:cNvPr id="2" name="t"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm/>' +
      '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">' +
      `<a:tbl><a:tblGrid>${'<a:gridCol w="1"/>'.repeat(3)}</a:tblGrid><a:tr h="1">${cells}</a:tr>` +
      '</a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>';
    const covered = `<a:tc gridSpan="5" hMerge="1">${blank}</a:tc>`;
    const document = parseXmlString(frame(`<a:tc gridSpan="4">${blank}</a:tc>${covered}`));
    const [shape] = parseSheet(document.root, '/ppt/slides/slide1.xml').shapes;
    applyAll(planInCell(shape!, { row: 0, col: 2 }, (cell) => planRetext(cell, [['new']])));
    const typed = blank.replace('<a:p/>', '<a:p><a:r><a:t>new</a:t></a:r></a:p>');
    assert.equal(
      serializeXmlString(document),
      frame(`<a:tc gridSpan="2">${blank}</a:tc>${covered}<a:tc>${typed}</a:tc>`),
    );
  });
});

describe('a copy', () => {
  it('is one all the way down, so that what is done to it is not done to the original', () => {
    const { root } = parseXmlString('<a><b c="1">x<d/><!-- e --></b></a>');
    const copy = cloneOf(root);
    const inside = (element: XElement): XElement => childElements(element)[0]!;
    const said = (element: XElement): string =>
      inside(element)
        .children.map((one) => (one.type === 'element' ? one.qname : one.type))
        .join(' ');
    applyEdits([
      { kind: 'setAttribute', element: inside(copy), qname: 'c', value: '2' },
      { kind: 'removeChild', parent: inside(copy), node: inside(inside(copy)) },
    ]);
    assert.deepEqual([said(root), said(copy)], ['text d comment', 'text comment']);
    assert.deepEqual(
      [root, copy].map((one) => inside(one).attributes.map(({ value }) => value)),
      [['1'], ['2']],
    );
    for (const child of inside(copy).children) assert.equal(child.parent, inside(copy));
  });
});

describe('what a frame holds', () => {
  it('is said by its kind, or as a graphic where that is not known', () => {
    const office = 'http://schemas.openxmlformats.org';
    const kindOf = (data: string): string =>
      graphicKind(
        parseXmlString(`<p:graphicFrame ${PREFIXES}><p:xfrm/>${data}</p:graphicFrame>`).root,
      );
    const holding = (uri: string): string =>
      kindOf(`<a:graphic><a:graphicData uri="${uri}"/></a:graphic>`);
    assert.equal(holding(`${office}/drawingml/2006/chart`), 'chart');
    assert.equal(holding(`${office}/drawingml/2006/table`), 'table');
    assert.equal(holding(`${office}/drawingml/2006/diagram`), 'SmartArt');
    assert.equal(holding(`${office}/presentationml/2006/ole`), 'OLE object');
    assert.equal(holding('urn:example:else'), 'graphic');
    assert.equal(kindOf('<a:graphic><a:graphicData/></a:graphic>'), 'graphic');
    assert.equal(kindOf('<a:graphic/>'), 'graphic');
  });
});
