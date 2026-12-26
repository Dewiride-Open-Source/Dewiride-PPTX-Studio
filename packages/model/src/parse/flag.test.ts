/** Every flag the model reads, in the four spellings PowerPoint opens and in some it refuses. */

import { parseXmlString } from '@pptx-studio/xml';
import { describe, expect, it } from 'vitest';

import { ModelError } from '../errors.js';
import type { Table } from '../table.js';
import type { TextBody } from '../text.js';
import type { Shape } from '../types.js';
import { parseSheet } from './sheet.js';

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
  ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
  ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const BLACK = '<a:srgbClr val="000000"/>';
const STOPS = `<a:gsLst><a:gs pos="0">${BLACK}</a:gs><a:gs pos="100000">${BLACK}</a:gs></a:gsLst>`;

/** A slide whose one shape has all this in it, and `@showMasterSp` as given. */
function sheetOf(shape: string, showMasterSp = ''): ReturnType<typeof parseSheet> {
  const xml =
    `<p:sld ${NS}${showMasterSp}><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/>` +
    `<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>${shape}</p:spTree></p:cSld>` +
    '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>';
  return parseSheet(parseXmlString(xml).root, '/ppt/slides/slide1.xml');
}

const shapeOf = (spPr: string, cNvPr = '', nvPr = '', body = ''): Shape => {
  const xml =
    `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"${cNvPr}/><p:cNvSpPr/><p:nvPr>${nvPr}</p:nvPr>` +
    `</p:nvSpPr><p:spPr>${spPr}</p:spPr>${body}</p:sp>`;
  const [shape] = sheetOf(xml).shapes;
  if (shape === undefined) throw new Error('no shape');
  return shape;
};

/** One attribute of the only thing of its kind in a shape. */
const effectOf = (markup: string): object =>
  shapeOf(`<a:effectLst>${markup}</a:effectLst>`).effects?.[0] ?? {};
const pathOf = (flags: string): object => {
  const { geometry } = shapeOf(
    `<a:custGeom><a:pathLst><a:path${flags}><a:close/></a:path></a:pathLst></a:custGeom>`,
  );
  return (geometry?.kind === 'custom' && geometry.geometry.pathLst[0]) || {};
};
const tableOf = (inner: { tblPr?: string; tc?: string; tcPr?: string }): Table | undefined =>
  sheetOf(
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="3" name="t"/><p:cNvGraphicFramePr/><p:nvPr/>' +
      '</p:nvGraphicFramePr><p:xfrm/><a:graphic>' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>' +
      `<a:tblPr${inner.tblPr ?? ''}/><a:tblGrid><a:gridCol w="1"/></a:tblGrid><a:tr h="1">` +
      `<a:tc${inner.tc ?? ''}><a:tcPr${inner.tcPr ?? ''}/></a:tc></a:tr></a:tbl>` +
      '</a:graphicData></a:graphic></p:graphicFrame>',
  ).shapes[0]?.table;
const textOf = (bodyPr: string, inner = '<a:p/>'): TextBody | undefined =>
  shapeOf('', '', '', `<p:txBody><a:bodyPr${bodyPr}/>${inner}</p:txBody>`).text;

interface Flag {
  readonly of: string;
  readonly name: string;
  /** What is read off a shape with the attribute as it is written here. */
  readonly read: (written: string) => object;
  readonly as?: string;
  /** What it is where nothing is written: the schema's default, or `undefined` where it cascades. */
  readonly absent: boolean | undefined;
}

const FLAGS: readonly Flag[] = [
  ...(['flipH', 'flipV'] as const).map((name) => ({
    of: 'a:xfrm',
    name,
    absent: false,
    read: (written: string) => shapeOf(`<a:xfrm${written}/>`).xfrm ?? {},
  })),
  { of: 'p:cNvPr', name: 'hidden', absent: false, read: (written) => shapeOf('', written) },
  {
    of: 'p:ph',
    name: 'hasCustomPrompt',
    absent: false,
    read: (written) => shapeOf('', '', `<p:ph${written}/>`).placeholder ?? {},
  },
  { of: 'a:path', name: 'stroke', absent: true, read: pathOf },
  { of: 'a:path', name: 'extrusionOk', absent: true, read: pathOf },
  {
    of: 'a:gradFill',
    name: 'rotWithShape',
    absent: true,
    read: (written) => shapeOf(`<a:gradFill${written}>${STOPS}</a:gradFill>`).fill ?? {},
  },
  {
    of: 'a:lin',
    name: 'scaled',
    absent: false,
    read: (written) => {
      const { fill } = shapeOf(`<a:gradFill>${STOPS}<a:lin ang="0"${written}/></a:gradFill>`);
      return (fill?.type === 'gradient' && fill.shade) || {};
    },
  },
  {
    of: 'a:blipFill',
    name: 'rotWithShape',
    absent: true,
    read: (written) =>
      shapeOf(`<a:blipFill${written}><a:blip r:embed="rId2"/></a:blipFill>`).fill ?? {},
  },
  {
    of: 'a:clrChange',
    name: 'useA',
    as: 'useAlpha',
    absent: true,
    read: (written) => {
      const change = `<a:clrFrom>${BLACK}</a:clrFrom><a:clrTo>${BLACK}</a:clrTo>`;
      const { fill } = shapeOf(
        `<a:blipFill><a:blip r:embed="rId2"><a:clrChange${written}>${change}</a:clrChange></a:blip></a:blipFill>`,
      );
      return (fill?.type === 'blip' && fill.effects[0]) || {};
    },
  },
  ...(['outerShdw', 'innerShdw'] as const).map((shadow) => ({
    of: `a:${shadow}`,
    name: 'rotWithShape',
    absent: true,
    read: (written: string) => effectOf(`<a:${shadow}${written}>${BLACK}</a:${shadow}>`),
  })),
  {
    of: 'a:reflection',
    name: 'rotWithShape',
    absent: true,
    read: (written) => effectOf(`<a:reflection${written}/>`),
  },
  { of: 'a:blur', name: 'grow', absent: true, read: (written) => effectOf(`<a:blur${written}/>`) },
  {
    of: 'p:sld',
    name: 'showMasterSp',
    as: 'showMasterShapes',
    absent: true,
    read: (written) => sheetOf('', written),
  },
  ...(['rtl', 'firstRow', 'firstCol', 'lastRow', 'lastCol', 'bandRow', 'bandCol'] as const).map(
    (name) => ({
      of: 'a:tblPr',
      name,
      absent: false,
      read: (written: string) => tableOf({ tblPr: written })?.props ?? {},
    }),
  ),
  ...(['hMerge', 'vMerge'] as const).map((name) => ({
    of: 'a:tc',
    name,
    absent: false,
    read: (written: string) => tableOf({ tc: written })?.rows[0]?.cells[0] ?? {},
  })),
  {
    of: 'a:tcPr',
    name: 'anchorCtr',
    absent: undefined,
    read: (written) => tableOf({ tcPr: written })?.rows[0]?.cells[0]?.props ?? {},
  },
  ...(
    [
      'anchorCtr',
      'upright',
      'rtlCol',
      'spcFirstLastPara',
      'compatLnSpc',
      'fromWordArt',
      'forceAA',
    ] as const
  ).map((name) => ({
    of: 'a:bodyPr',
    name,
    absent: undefined,
    read: (written: string) => textOf(written)?.bodyPr ?? {},
  })),
  ...(['rtl', 'eaLnBrk', 'latinLnBrk', 'hangingPunct'] as const).map((name) => ({
    of: 'a:pPr',
    name,
    absent: undefined,
    read: (written: string) =>
      textOf('', `<a:p><a:pPr${written}/></a:p>`)?.paragraphs[0]?.props ?? {},
  })),
  ...(['b', 'i', 'noProof'] as const).map((name) => ({
    of: 'a:rPr',
    name,
    absent: undefined,
    read: (written: string) => {
      const run = `<a:p><a:r><a:rPr${written}/><a:t>x</a:t></a:r></a:p>`;
      const [content] = textOf('', run)?.paragraphs[0]?.content ?? [];
      return (content?.kind === 'run' && content.props) || {};
    },
  })),
];

describe('a shape without the element its name and flag are on', () => {
  it('is not hidden, and has no name', () => {
    const [shape] = sheetOf('<p:sp><p:nvSpPr><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>').shapes;
    expect(shape).toMatchObject({ hidden: false, name: '', descr: null });
  });
});

describe.each(FLAGS)('$of/@$name', ({ of, name, read, as = name, absent }) => {
  const valueOf = (written: string): unknown => Object.entries(read(written));
  const has = (value: boolean | undefined): unknown => expect.arrayContaining([[as, value]]);

  it('is what the schema says where it is not written', () => {
    expect(valueOf('')).toEqual(has(absent));
  });

  it.each([
    ['1', true],
    ['true', true],
    ['0', false],
    ['false', false],
  ])('reads "%s" as %s', (written, value) => {
    expect(valueOf(` ${name}="${written}"`)).toEqual(has(value));
  });

  it.each(['on', 'off', 'TRUE', 't', 'yes', '2', '-1', ' 1 ', ''])('refuses "%s"', (written) => {
    let thrown: unknown;
    try {
      read(` ${name}="${written}"`);
    } catch (error) {
      thrown = error;
    }
    expect(thrown).toBeInstanceOf(ModelError);
    expect(thrown).toMatchObject({
      code: 'MODEL_FLAG',
      partName: '/ppt/slides/slide1.xml',
      detail: name,
      message: `${of}/@${name} is "${written}", which is not 1, true, 0 or false`,
    });
  });
});
