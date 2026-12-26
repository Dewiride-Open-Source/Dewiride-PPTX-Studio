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
const ACCENTS = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
const LINKS = [...ACCENTS, 'hlink', 'folHlink'];
const FONT = '<a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/>';

const master: Sheet = {
  ...parseSheet(
    parseXmlString(
      `<p:sldMaster ${NS}><p:cSld>${TREE}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" ` +
        `${LINKS.map((slot) => `${slot}="${slot}"`).join(' ')}/></p:sldMaster>`,
    ).root,
    '/ppt/slideMasters/slideMaster1.xml',
  ),
  parent: null,
  theme: parseTheme(
    parseXmlString(
      `<a:theme ${NS} name="T"><a:themeElements><a:clrScheme name="T">` +
        ['dk1', 'lt1', 'dk2', 'lt2', ...LINKS]
          .map((slot) => `<a:${slot}><a:srgbClr val="000000"/></a:${slot}>`)
          .join('') +
        `</a:clrScheme><a:fontScheme name="T"><a:majorFont>${FONT}</a:majorFont><a:minorFont>${FONT}</a:minorFont>` +
        '</a:fontScheme><a:fmtScheme name="T"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/>' +
        '<a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>',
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
