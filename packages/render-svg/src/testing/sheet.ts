/**
 * A slide from its shapes' markup, for the tests of this package: a plain master, and an Arial
 * theme.
 */

import { parseSheet, parseTheme, type Sheet } from '@pptx-studio/model';
import { parseXmlString } from '@pptx-studio/xml';

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const TREE =
  '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';

/** The theme's colours by slot; every accent differs from its neighbours. */
const SCHEME: Readonly<Record<string, string>> = {
  dk1: '000000',
  lt1: 'FFFFFF',
  dk2: '44546A',
  lt2: 'E7E6E6',
  accent1: '4472C4',
  accent2: 'ED7D31',
  accent3: 'A5A5A5',
  accent4: 'FFC000',
  accent5: '5B9BD5',
  accent6: '70AD47',
  hlink: '0563C1',
  folHlink: '954F72',
};

const slots = (names: readonly string[]): string =>
  names.map((name) => `${name}="${name}"`).join(' ');
const ACCENTS = Object.keys(SCHEME).slice(4);
const COLOR_MAP = `bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" ${slots(ACCENTS)}`;

const colors = Object.entries(SCHEME)
  .map(([slot, hex]) => `<a:${slot}><a:srgbClr val="${hex}"/></a:${slot}>`)
  .join('');
const fonts = ['majorFont', 'minorFont']
  .map(
    (slot) =>
      `<a:${slot}><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:${slot}>`,
  )
  .join('');
const fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
const line = (w: number): string => `<a:ln w="${String(w)}">${fill}</a:ln>`;
const plain = '<a:effectStyle><a:effectLst/></a:effectStyle>';
const formats =
  `<a:fillStyleLst>${fill.repeat(3)}</a:fillStyleLst>` +
  `<a:lnStyleLst>${line(6350)}${line(12700)}${line(19050)}</a:lnStyleLst>` +
  `<a:effectStyleLst>${plain.repeat(3)}</a:effectStyleLst>` +
  `<a:bgFillStyleLst>${fill.repeat(3)}</a:bgFillStyleLst>`;

const master: Sheet = {
  ...parseSheet(
    parseXmlString(
      `<p:sldMaster ${NS}><p:cSld>${TREE}</p:spTree></p:cSld><p:clrMap ${COLOR_MAP}/></p:sldMaster>`,
    ).root,
    '/ppt/slideMasters/slideMaster1.xml',
  ),
  parent: null,
  theme: parseTheme(
    parseXmlString(
      `<a:theme ${NS} name="T"><a:themeElements><a:clrScheme name="T">${colors}</a:clrScheme>` +
        `<a:fontScheme name="T">${fonts}</a:fontScheme><a:fmtScheme name="T">${formats}</a:fmtScheme>` +
        '</a:themeElements></a:theme>',
    ).root,
    '/ppt/theme/theme1.xml',
  ),
  tableStyles: new Map(),
};

/** A slide holding `shapes`, on the plain master. */
export function slideOf(shapes: string): Sheet {
  const { root } = parseXmlString(
    `<p:sld ${NS}><p:cSld>${TREE}${shapes}</p:spTree></p:cSld>` +
      '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>',
  );
  return {
    ...parseSheet(root, '/ppt/slides/slide1.xml'),
    parent: master,
    theme: null,
    tableStyles: new Map(),
  };
}

/** A `p:graphicFrame` around a table's markup, its frame in EMU and its `p:cNvPr/@id` 2. */
export function tableFrameXml(
  table: string,
  [x, y, cx, cy]: readonly [number, number, number, number] = [0, 0, 0, 0],
): string {
  return (
    '<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="table"/><p:cNvGraphicFramePr/><p:nvPr/>' +
    `</p:nvGraphicFramePr><p:xfrm><a:off x="${String(x)}" y="${String(y)}"/>` +
    `<a:ext cx="${String(cx)}" cy="${String(cy)}"/></p:xfrm><a:graphic>` +
    `<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">${table}` +
    '</a:graphicData></a:graphic></p:graphicFrame>'
  );
}
