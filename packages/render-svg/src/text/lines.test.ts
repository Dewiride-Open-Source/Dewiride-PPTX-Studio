import { describe, expect, it } from 'vitest';

import { parseSheet, parseTheme } from '@pptx-studio/model';
import type { FaceBox, RunFont } from '@pptx-studio/text';
import { parseXmlString } from '@pptx-studio/xml';

import spacing from '../../../../corpus/ground-truth/line-spacing.json' with { type: 'json' };
import { layoutSheet, type Placed } from '../layout.js';
import { EMU_PER_POINT } from '../transform.js';

import { createTextEngine, textBlockOf } from './draw.js';
import type { TextBlock } from './layout.js';

/* -------------------------------------------------------------------------- */
/* experiment T15, replayed from its markup                                   */
/* -------------------------------------------------------------------------- */

/** One string PowerPoint drew: along its line, then across the lines, from the corner they start at. */
type Drawn = readonly [text: string, along: number, across: number];

interface Body {
  readonly id: string;
  readonly asks: string;
  readonly width: number;
  readonly attrs: string;
  readonly xml: string;
  readonly height?: number;
  readonly drawn: readonly Drawn[];
}

const bodies = spacing.bodies as unknown as readonly Body[];
const stacks = spacing.stacks as unknown as readonly {
  readonly id: string;
  readonly xml: string;
  readonly lines: readonly (readonly [text: string, baseline: number])[];
  readonly height: number;
}[];
const outers = spacing.outer as unknown as readonly {
  readonly kept: boolean;
  readonly anchor: string;
  readonly before: number;
  readonly after: number;
  readonly pct: number;
  readonly lines: readonly [number, number];
}[];
const justified = spacing.justified as unknown as readonly {
  readonly align: string;
  readonly ends: readonly number[];
}[];

/** One unit of the export, 0.12 pt, and a glyph whose own advance or rise was rounded first. */
const UNIT = 0.12;
const near = (a: number, b: number, units = 1.7): boolean => Math.abs(a - b) <= units * UNIT;

const boxes = new Map(
  (spacing.faces as readonly { face: string; ascent: number; descent: number }[]).map(
    ({ face, ascent, descent }): [string, FaceBox] => [
      face,
      { ascent, descent, ideographic: 0.14 },
    ],
  ),
);
const faceBox = {
  box: (family: string): FaceBox => {
    const box = boxes.get(family);
    if (box === undefined) throw new Error(`the fixture has no box for ${family}`);
    return box;
  },
};

/** The advances the replay needs, in ems: whole tables of a face where a probe reads past its first run. */
const ARIAL: Readonly<Record<string, number>> = {
  a: 1139,
  b: 1139,
  c: 1024,
  d: 1139,
  A: 1366,
  '•': 717,
};
const measurer = {
  measure(text: string, { family, sz }: RunFont): { width: number } {
    const em = [...text].reduce((sum, char) => {
      if (family === 'Courier New') return sum + 1229 / 2048;
      if (family === 'MS Gothic') return sum + (char > '\u2e80' ? 1 : 0.5);
      return sum + (ARIAL[char] ?? 1139) / 2048;
    }, 0);
    return { width: (em * sz) / 100 };
  },
};

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const TREE =
  '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
const COLORS = ['dk1', 'lt1', 'dk2', 'lt2', 'accent1', 'accent2', 'accent3', 'accent4']
  .concat(['accent5', 'accent6', 'hlink', 'folHlink'])
  .map((slot) => `<a:${slot}><a:srgbClr val="000000"/></a:${slot}>`)
  .join('');
const FONTS = ['majorFont', 'minorFont']
  .map(
    (slot) =>
      `<a:${slot}><a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/></a:${slot}>`,
  )
  .join('');
const master = {
  ...parseSheet(
    parseXmlString(
      `<p:sldMaster ${NS}><p:cSld>${TREE}</p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" ` +
        ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']
          .map((slot) => `${slot}="${slot}"`)
          .join(' ') +
        '/></p:sldMaster>',
    ).root,
    '/ppt/slideMasters/slideMaster1.xml',
  ),
  parent: null,
  theme: parseTheme(
    parseXmlString(
      `<a:theme ${NS} name="T"><a:themeElements><a:clrScheme name="T">${COLORS}</a:clrScheme><a:fontScheme name="T">` +
        `${FONTS}</a:fontScheme><a:fmtScheme name="T"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/>` +
        '<a:bgFillStyleLst/></a:fmtScheme></a:themeElements></a:theme>',
    ).root,
    '/ppt/theme/theme1.xml',
  ),
};

const engine = createTextEngine({ measurer, faceBox });
const HEIGHT = 500;

/** The block of a text box with no insets, as the experiment writes one. */
function blockOf(paragraphs: string, attrs = '', width = 200): TextBlock {
  const emu = (points: number): string => String(points * EMU_PER_POINT);
  const slide = parseXmlString(
    `<p:sld ${NS}><p:cSld>${TREE}<p:sp><p:nvSpPr><p:cNvPr id="2" name="body"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(width)}" cy="${emu(HEIGHT)}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
      `<p:txBody><a:bodyPr wrap="square" lIns="0" tIns="0" rIns="0" bIns="0" ${attrs}/><a:lstStyle/>${paragraphs}</p:txBody>` +
      '</p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>',
  );
  const sheet = {
    ...parseSheet(slide.root, '/ppt/slides/slide1.xml'),
    parent: master,
    theme: null,
  };
  const block = textBlockOf(layoutSheet(sheet)[0] as Placed, engine);
  if (block === null) throw new Error('the body has no text');
  return block;
}

/** Every string a block draws, where the export would record it. */
function drawnBy(block: TextBlock, attrs: string): readonly Drawn[] {
  const fromLeft = /"(mongolianVert|wordArtVert)"/.test(attrs);
  const place = (text: string, along: number, across: number): Drawn => {
    const top = across - block.boxPt.topPt;
    return [text.trim(), along - block.boxPt.leftPt, fromLeft ? block.boxPt.heightPt - top : top];
  };
  return block.lines.flatMap((line) =>
    [...line.bullet, ...line.pieces].flatMap((piece) => {
      if (piece.upright.length === 0) {
        return [place(piece.text, line.leftPt + piece.leftPt, line.baselinePt - piece.risePt)];
      }
      // An East Asian glyph is recorded from its vertical face's baseline, a descent short of its side.
      const descent = /eaVert|mongolianVert/.test(attrs)
        ? (faceBox.box(piece.font.family).descent * piece.font.sz) / 100
        : 0;
      return piece.upright.map((glyph) =>
        place(glyph.text, line.leftPt + glyph.alongPt, line.topPt + glyph.acrossPt - descent),
      );
    }),
  );
}

const heightOf = (block: TextBlock): number => {
  const last = block.lines.at(-1);
  return last === undefined ? 0 : last.topPt + last.heightPt;
};

describe('a body, set as PowerPoint set it', () => {
  it('has every kind of question in the fixture', () => {
    expect([...new Set(bodies.map(({ asks }) => asks))].sort()).toEqual([
      'column',
      'mirrored',
      'right',
      'shared',
      'travel',
      'turned',
      'width',
    ]);
    expect(bodies.length).toBeGreaterThan(95);
  });

  it.each(bodies.map((body) => [body.id, body] as const))('%s', (_, body) => {
    const block = blockOf(body.xml, body.attrs, body.width);
    const drawn = drawnBy(block, body.attrs);
    expect(drawn.map(([text]) => text)).toEqual(body.drawn.map(([text]) => text));
    // An upright glyph's place along its column is T10's question, not this one's.
    const upright = body.attrs !== '';
    body.drawn.forEach(([text, along, across], i) => {
      const [, mine, mineAcross] = drawn[i] as Drawn;
      if (!upright)
        expect(near(mine, along), `${text} along: ${String(mine)} for ${String(along)}`).toBe(true);
      expect(
        near(mineAcross, across),
        `${text} across: ${String(mineAcross)} for ${String(across)}`,
      ).toBe(true);
    });
    if (body.height !== undefined) expect(heightOf(block)).toBeCloseTo(body.height, 1.9);
  });
});

describe('a stack of lines, set as PowerPoint set it', () => {
  it.each(stacks.map((stack) => [stack.id, stack] as const))('%s', (_, stack) => {
    const block = blockOf(stack.xml);
    const drawn = drawnBy(block, '').filter(([text]) => text !== '');
    expect(drawn.map(([text]) => text)).toEqual(stack.lines.map(([text]) => text.trim()));
    stack.lines.forEach(([text, baseline], i) => {
      const across = (drawn[i] as Drawn)[2];
      expect(near(across, baseline), `${text}: ${String(across)} for ${String(baseline)}`).toBe(
        true,
      );
    });
    expect(heightOf(block)).toBeCloseTo(stack.height, 1.9);
  });
});

describe('the space before the first paragraph and after the last', () => {
  it.each(outers.map((probe) => [JSON.stringify({ ...probe, lines: undefined }), probe] as const))(
    '%s',
    (_, { kept, anchor, before, after, pct, lines }) => {
      const paragraph = (letter: string): string =>
        `<a:p><a:pPr><a:lnSpc><a:spcPct val="${String(pct * 1000)}"/></a:lnSpc><a:spcBef><a:spcPts val="${String(before * 100)}"/>` +
        `</a:spcBef><a:spcAft><a:spcPts val="${String(after * 100)}"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="2000"/>` +
        `<a:t>${letter}</a:t></a:r></a:p>`;
      const block = blockOf(
        paragraph('A') + paragraph('B'),
        `anchor="${anchor}" spcFirstLastPara="${kept ? '1' : '0'}"`,
      );
      block.lines.forEach(({ baselinePt }, i) => {
        expect(
          near(baselinePt, lines[i] as number),
          `${String(baselinePt)} for ${String(lines[i])}`,
        ).toBe(true);
      });
    },
  );
});

describe('a justified line', () => {
  it.each(justified.map(({ align, ends }) => [align, ends] as const))('%s', (align, ends) => {
    const run = (text: string): string =>
      `<a:r><a:rPr lang="en-US" sz="2000"/><a:t>${text}</a:t></a:r>`;
    const block = blockOf(
      `<a:p><a:pPr algn="${align}"/>${run('aa bb cc')}<a:br><a:rPr lang="en-US" sz="2000"/></a:br>${run('dd ee ff')}</a:p>`,
    );
    // The body's right edge is at 220 on the slide.
    expect(block.lines.map((line) => line.wordSpacingPt > 0)).toEqual(ends.map((end) => end > 215));
  });
});
