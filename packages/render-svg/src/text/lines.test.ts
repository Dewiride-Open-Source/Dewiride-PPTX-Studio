import { describe, expect, it } from 'vitest';

import { parseSheet, parseTheme } from '@pptx-studio/model';
import { toHexColor } from '@pptx-studio/paint';
import { SOFT_HYPHEN, type FaceBox, type FaceRules, type RunFont } from '@pptx-studio/text';
import { parseXmlString } from '@pptx-studio/xml';

import spacing from '../../../../corpus/ground-truth/line-spacing.json' with { type: 'json' };
import { layoutSheet, type Placed } from '../layout.js';
import { serializeSvg, type SvgElement } from '../node.js';
import { EMU_PER_POINT } from '../transform.js';

import { createTextEngine, textBlocksOf, type TextEngine } from './draw.js';
import { textNodes } from './emit.js';
import type { TextBlock } from './layout.js';
import type { TextLine } from './lines.js';

/* -------------------------------------------------------------------------- */
/* experiment T15, replayed from its markup                                   */
/* -------------------------------------------------------------------------- */

/**
 * One string PowerPoint drew: where its first character starts along its line, its baseline across
 * the lines, both from the corner they start at, and where its last character starts.
 */
type Drawn = readonly [text: string, along: number, across: number, last: number];
/** One rule or highlight: its two ends along the line, and its two edges across it. */
type Painted = readonly [color: string, from: number, to: number, top: number, bottom: number];

interface Body {
  readonly id: string;
  readonly asks: string;
  readonly width: number;
  readonly attrs: string;
  readonly xml: string;
  readonly height?: number;
  readonly drawn: readonly Drawn[];
  readonly painted?: readonly Painted[];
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

/** One unit of the export, 0.12 pt, and a glyph whose own advance or rise was rounded first. */
const UNIT = 0.12;
const near = (a: number, b: number, withinPt = 1.7 * UNIT): boolean => Math.abs(a - b) <= withinPt;
/** The same along a line, where the export rounds every advance; null is a place nobody knows. */
const reaches = (seen: number, mine: number | null): boolean =>
  mine === null || near(seen, mine, 1.7 * UNIT + 0.003 * seen);

const IDEOGRAPHIC = 0.14;
const faces = new Map(
  (
    spacing.faces as readonly {
      face: string;
      ascent: number;
      descent: number;
      rules?: FaceRules;
    }[]
  ).map((face) => [face.face, face]),
);
const faceBox = {
  box: (family: string): FaceBox => {
    const face = faces.get(family);
    if (face === undefined) throw new Error(`the fixture has no box for ${family}`);
    return { ascent: face.ascent, descent: face.descent, ideographic: IDEOGRAPHIC };
  },
};
const rulesFor = (family: string): FaceRules => {
  const rules = faces.get(family)?.rules;
  if (rules === undefined) throw new Error(`the fixture has no rules for ${family}`);
  return rules;
};

/** The advances the replay needs, in font units: a face where a probe reads past its first run. */
const ADVANCES: Readonly<Record<string, Readonly<Record<string, number>>>> = {
  Arial: {
    ' ': 569,
    a: 1139,
    b: 1139,
    c: 1024,
    d: 1139,
    A: 1366,
    B: 1366,
    C: 1479,
    D: 1479,
    E: 1366,
    W: 1933,
    i: 455,
    '@': 2079,
    '-': 682,
    '•': 717,
  },
  'Snap ITC': { a: 1292, b: 1284 },
  Tahoma: {
    ' ': 640,
    a: 1075,
    b: 1132,
    '1': 1118,
    '2': 1118,
    '.': 620,
    ก: 1219,
    ข: 1255,
    ง: 1008,
  },
};
const isMark = (char: string): boolean => /^\p{M}$/u.test(char);
/** A character's advance in ems, or null where the replay has none for its face. */
function advanceIn(family: string, char: string): number | null {
  if (isMark(char)) return 0;
  if (family === 'Courier New') return 1229 / 2048;
  if (family === 'MS Gothic') return char > '\u2e80' ? 1 : 0.5;
  const units = ADVANCES[family]?.[char];
  return units === undefined ? null : units / 2048;
}
const measurer = {
  measure(text: string, { family, sz }: RunFont): { width: number } {
    if (text.includes(SOFT_HYPHEN)) throw new Error('a soft hyphen has no width to measure');
    const em = [...text].reduce((sum, char) => sum + (advanceIn(family, char) ?? 0.55), 0);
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
  tableStyles: new Map(),
};

const replay = createTextEngine({ measurer, faceBox, rulesFor });
const HEIGHT = 500;

/** The block of a text box with no insets, as the experiment writes one. */
function blockOf(
  paragraphs: string,
  attrs = '',
  width = 200,
  engine: TextEngine = replay,
): TextBlock {
  const emu = (points: number): string => String(points * EMU_PER_POINT);
  const slide = parseXmlString(
    `<p:sld ${NS}><p:cSld>${TREE}<p:sp><p:nvSpPr><p:cNvPr id="2" name="body"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(width)}" cy="${emu(HEIGHT)}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
      `<p:txBody><a:bodyPr ${attrs.includes('wrap=') ? '' : 'wrap="square" '}lIns="0" tIns="0" rIns="0" bIns="0" ${attrs}/><a:lstStyle/>${paragraphs}</p:txBody>` +
      '</p:sp></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>',
  );
  const sheet = {
    ...parseSheet(slide.root, '/ppt/slides/slide1.xml'),
    parent: master,
    theme: null,
    tableStyles: new Map(),
  };
  const [body] = textBlocksOf(layoutSheet(sheet, engine)[0] as Placed, engine);
  if (body === undefined) throw new Error('the body has no text');
  return body.block;
}

/** One character a block draws, where the export would record it. */
interface Glyph {
  readonly char: string;
  /** Null after a character whose advance the replay does not know. */
  readonly along: number | null;
  readonly across: number;
}

/** A place in a block's lines, from the corner of the body they start at. */
function placerOf(
  block: TextBlock,
  attrs: string,
): (along: number, across: number) => [number, number] {
  const fromLeft = /"(mongolianVert|wordArtVert)"/.test(attrs);
  return (along, across) => {
    const top = across - block.boxPt.topPt;
    return [along - block.boxPt.leftPt, fromLeft ? block.boxPt.heightPt - top : top];
  };
}

/** A line's characters as a browser moves its pen, and how far along they are known. */
function glyphsOf(line: TextLine, attrs: string): { glyphs: Glyph[]; knownTo: number } {
  let knownTo = Infinity;
  const glyphs = [...line.bullet, ...line.pieces].flatMap((piece): Glyph[] => {
    const { family, sz } = piece.font;
    const sizePt = sz / 100;
    if (piece.upright.length > 0) {
      // An East Asian glyph is recorded at the start of its cell, on its vertical face's baseline.
      const turned = /eaVert|mongolianVert/.test(attrs);
      return piece.upright.map(({ text, alongPt, acrossPt }) => ({
        char: text,
        along: line.leftPt + alongPt - (turned ? (1 - IDEOGRAPHIC) * sizePt : 0),
        across: line.topPt + acrossPt - (turned ? faceBox.box(family).descent * sizePt : 0),
      }));
    }
    let at = line.leftPt + piece.leftPt;
    return [...piece.text].map((char): Glyph => {
      const glyph = {
        char,
        along: at > knownTo ? null : at,
        across: line.baselinePt - piece.risePt,
      };
      const em = advanceIn(family, char);
      if (em === null && !line.bullet.includes(piece)) knownTo = Math.min(knownTo, at);
      at += (em ?? 0.55) * sizePt + (isMark(char) ? 0 : piece.letterSpacingPt);
      if (char === ' ' || char === '\u00a0') at += piece.wordSpacingPt;
      return glyph;
    });
  });
  return { glyphs, knownTo };
}

/** What a line paints, those of one colour that touch joined as they are in the fixture. */
type Box = readonly [
  color: string,
  from: number | null,
  to: number | null,
  top: number,
  bottom: number,
];

function joined(boxes: readonly Box[]): readonly Box[] {
  const touch = (end: number | null, start: number | null): boolean =>
    end === null || start === null || start <= end + 1.7 * UNIT;
  const sorted = [...boxes].sort((a, b) =>
    near(a[3], b[3]) ? (a[1] ?? Infinity) - (b[1] ?? Infinity) : a[3] - b[3],
  );
  const out: Box[] = [];
  for (const box of sorted) {
    const [color, from, to, top, bottom] = box;
    const last = out.at(-1);
    if (
      last?.[0] === color &&
      touch(last[2], from) &&
      near(last[3], top) &&
      near(last[4], bottom)
    ) {
      out[out.length - 1] = [color, last[1], to, last[3], last[4]];
    } else out.push(box);
  }
  return out;
}

/** Everything a block draws and paints, in the fixture's own axes. */
function readingOf(
  block: TextBlock,
  attrs: string,
): { glyphs: readonly Glyph[]; painted: readonly Box[] } {
  const place = placerOf(block, attrs);
  const glyphs: Glyph[] = [];
  const painted: Box[] = [];
  for (const line of block.lines) {
    const drawn = glyphsOf(line, attrs);
    for (const { char, along, across } of drawn.glyphs) {
      if (char.trim() === '' || isMark(char)) continue;
      const [x, y] = place(along ?? 0, across);
      glyphs.push({ char, along: along === null ? null : x, across: y });
    }
    for (const box of [...line.highlights, ...line.rules]) {
      const heightPt = 'heightPt' in box ? box.heightPt : box.thickness;
      const [from, one] = place(line.leftPt + box.leftPt, line.baselinePt + box.topPt);
      const [to, other] = place(
        line.leftPt + box.leftPt + box.widthPt,
        line.baselinePt + box.topPt + heightPt,
      );
      const known = (along: number, x: number): number | null =>
        along > drawn.knownTo + 0.01 ? null : x;
      painted.push([
        box.color === null ? '000000' : toHexColor(box.color),
        known(line.leftPt + box.leftPt, from),
        known(line.leftPt + box.leftPt + box.widthPt, to),
        Math.min(one, other),
        Math.max(one, other),
      ]);
    }
  }
  return { glyphs, painted: joined(painted) };
}

const heightOf = (block: TextBlock): number => {
  const last = block.lines.at(-1);
  return last === undefined ? 0 : last.topPt + last.heightPt;
};

const at = (value: number | null): string => (value === null ? '?' : value.toFixed(2));

describe('a body, set as PowerPoint set it', () => {
  it('has every kind of question in the fixture', () => {
    expect([...new Set(bodies.map(({ asks }) => asks))].sort()).toEqual([
      'aligned',
      'centred',
      'column',
      'columnLit',
      'columnRuled',
      'hyphened',
      'lit',
      'mirrored',
      'right',
      'ruled',
      'shaped',
      'shared',
      'sized',
      'stacked',
      'stretched',
      'tagged',
      'travel',
      'turned',
      'width',
    ]);
    expect(bodies).toHaveLength(516);
  });

  it.each(bodies.map((body) => [body.id, body] as const))('%s', (_, body) => {
    const block = blockOf(body.xml, body.attrs, body.width);
    const { glyphs, painted } = readingOf(block, body.attrs);
    let from = 0;
    for (const [text, along, across, last] of body.drawn) {
      const letters = [...text].filter((char) => char.trim() !== '' && !isMark(char));
      const mine = glyphs.slice(from, (from += letters.length));
      const said = `${text} at ${at(along)}..${at(last)}, ${at(across)}; mine ${mine
        .map((glyph) => `${glyph.char} ${at(glyph.along)},${at(glyph.across)}`)
        .join(' ')}`;
      expect(mine.map(({ char }) => char).join(''), said).toBe(letters.join(''));
      const [first, end] = [mine[0], mine.at(-1)];
      expect(reaches(along, first?.along ?? null), said).toBe(true);
      expect(reaches(last, end?.along ?? null), said).toBe(true);
      expect(near(across, first?.across ?? NaN), said).toBe(true);
    }
    expect(glyphs.slice(from).map(({ char }) => char)).toEqual([]);

    const boxes = body.painted ?? [];
    const listed = (some: readonly Box[]): string =>
      some.map(([color, ...edges]) => `${color} ${edges.map(at).join(' ')}`).join(' | ');
    const said = `read ${listed(boxes)}; mine ${listed(painted)}`;
    expect(painted.length, said).toBe(boxes.length);
    boxes.forEach(([color, start, end, top, bottom], i) => {
      const mine = painted[i] as Box;
      expect(mine[0], said).toBe(color);
      expect(reaches(start, mine[1]) && reaches(end, mine[2]), said).toBe(true);
      expect(near(top, mine[3]) && near(bottom, mine[4]), said).toBe(true);
    });
    if (body.height !== undefined) expect(heightOf(block)).toBeCloseTo(body.height, 1.9);
  });
});

describe('a stack of lines, set as PowerPoint set it', () => {
  it.each(stacks.map((stack) => [stack.id, stack] as const))('%s', (_, stack) => {
    const block = blockOf(stack.xml);
    const drawn = block.lines.flatMap(({ bullet, pieces, baselinePt }) =>
      [bullet, pieces]
        .map((some) => some.map(({ text }) => text).join(''))
        .filter((text) => text.trim() !== '')
        .map((text) => [text.trim(), baselinePt] as const),
    );
    expect(drawn.map(([text]) => text)).toEqual(stack.lines.map(([text]) => text.trim()));
    stack.lines.forEach(([text, baseline], i) => {
      const [, mine] = drawn[i] as readonly [string, number];
      expect(near(mine, baseline), `${text}: ${at(mine)} for ${at(baseline)}`).toBe(true);
    });
    expect(heightOf(block)).toBeCloseTo(stack.height, 1.9);
  });
});

describe('what a paragraph says of its line breaks', () => {
  /** The lines of a text whose letters are 10 points wide and whose kanji are 20. */
  const linesOf = (attrs: string, lang: string, text: string, width: number): string[] =>
    blockOf(
      `<a:p><a:pPr ${attrs}/><a:r><a:rPr lang="${lang}" sz="2000"><a:latin typeface="MS Gothic"/>` +
        `</a:rPr><a:t>${text}</a:t></a:r></a:p>`,
      '',
      width,
    ).lines.map(({ pieces }) => pieces.map((piece) => piece.text).join(''));

  it('fills a line with part of a word only under @latinLnBrk (T3)', () => {
    expect(linesOf('', 'en-US', 'aa bbbb', 52)).toEqual(['aa ', 'bbbb']);
    expect(linesOf('latinLnBrk="0"', 'en-US', 'aa bbbb', 52)).toEqual(['aa ', 'bbbb']);
    expect(linesOf('latinLnBrk="1"', 'en-US', 'aa bbbb', 52)).toEqual(['aa bb', 'bb']);
  });

  it('hangs a full stop past its line unless @hangingPunct says not to (T3)', () => {
    expect(linesOf('', 'ja-JP', '日本。日', 45)).toEqual(['日本。', '日']);
    expect(linesOf('hangingPunct="1"', 'ja-JP', '日本。日', 45)).toEqual(['日本。', '日']);
    expect(linesOf('hangingPunct="0"', 'ja-JP', '日本。日', 45)).toEqual(['日', '本。', '日']);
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

/* -------------------------------------------------------------------------- */
/* the browser's own pen                                                      */
/* -------------------------------------------------------------------------- */

/** Chromium's layout unit, a sixty-fourth of a pixel: of a point, on a slide 960 wide. ADR 0068. */
const LAYOUT_UNIT_PT = 1 / 64;
/** What three decimals can move a number a renderer writes. */
const WRITTEN_PT = 0.0005;
/** What single precision can move a place on a slide: two steps of a number under 1024. */
const FLOAT_PT = 2 ** -13;

/** The whole layout units a browser might make of a width. */
const TAKEN = {
  up: Math.ceil,
  nearest: Math.round,
  down: Math.floor,
  kept: (units: number): number => units,
};

/** How far a value is past a reach either side of nothing. */
const past = (value: number, reach: number): number => Math.max(Math.abs(value) - reach, 0);

/** One flowing piece as a browser has it, beside what the layout set. */
interface Pen {
  readonly text: string;
  /** How far it starts from where its pen was moved to, or stands off its baseline. */
  readonly misplaced: number;
  /** How wide the browser has it, how wide the layout, and how loosely the layout's is known. */
  readonly width: readonly [drawnPt: number, setPt: number, loosePt: number];
}

/** How far a piece's width in a browser is from its layout's, taken into layout units one way. */
function missized({ width: [drawnPt, setPt, loosePt] }: Pen, taken: keyof typeof TAKEN): number {
  const units = (pt: number): number => TAKEN[taken](pt / LAYOUT_UNIT_PT) * LAYOUT_UNIT_PT;
  const [least, most] = [units(setPt - loosePt) - FLOAT_PT, units(setPt + loosePt) + FLOAT_PT];
  return Math.max(least - drawnPt, drawnPt - most, 0);
}

/** Each piece a browser lets flow: where its pen is against the layout's, and how wide it is. */
function pensOf(block: TextBlock, page = ''): readonly Pen[] {
  const holder = document.createElement('div');
  holder.style.cssText = page;
  const [group] = textNodes(block, { x: 0, y: 0, cx: 0, cy: 0 });
  holder.innerHTML =
    '<svg xmlns="http://www.w3.org/2000/svg" width="960" height="540" viewBox="0 0 12192000 6858000">' +
    `${serializeSvg(group as SvgElement)}</svg>`;
  document.body.append(holder);
  const drawn = [...holder.querySelectorAll('text')].filter((el) => !el.hasAttribute('transform'));
  const pens = block.lines.flatMap((line) =>
    [line.pieces, line.bullet].flatMap((pieces) => {
      const flowing = pieces.filter(({ upright }) => upright.length === 0);
      if (flowing.length === 0) return [];
      const el = drawn.shift() as SVGTextElement;
      let from = 0;
      // Where the piece before ended: for the browser, and in the layout.
      let pen: { readonly drawnPt: number; readonly setPt: number } | null = null;
      return flowing.map((piece, at): Pen => {
        const { text, widthPt } = piece;
        const start = el.getStartPositionOfChar(from);
        const end = el.getEndPositionOfChar((from += text.length) - 1);
        const [x, y] = [line.leftPt + piece.leftPt, line.baselinePt - piece.risePt];
        // A `dx` moves the pen as far as the layout does, wherever the pieces before left it.
        const moved = pen === null ? start.x - x : start.x - pen.drawnPt - (x - pen.setPt);
        const spacings = [piece.letterSpacingPt, piece.wordSpacingPt].filter((pt) => pt !== 0);
        pen = { drawnPt: end.x, setPt: x + widthPt };
        return {
          text,
          misplaced: Math.max(
            past(moved, WRITTEN_PT + FLOAT_PT),
            // The line's `y` is one written number, and each piece so far may add a `dy`.
            past(start.y - y, (at + 2) * WRITTEN_PT + FLOAT_PT),
          ),
          // A spacing is written once and added for each character at most.
          width: [end.x - start.x, widthPt, spacings.length * text.length * WRITTEN_PT + FLOAT_PT],
        };
      });
    }),
  );
  expect(drawn).toEqual([]);
  holder.remove();
  return pens;
}

/** How far each flowing piece is from where Chromium lays it out, and nothing where it is there. */
const driftsOf = (block: TextBlock, page = ''): readonly { text: string; drift: number }[] =>
  pensOf(block, page).map((pen) => ({
    text: pen.text,
    drift: Math.max(pen.misplaced, missized(pen, 'up')),
  }));

describe('a line as a browser draws it', () => {
  let measured: readonly (Pen & { readonly id: string })[] | undefined;
  /** Every flowing piece of T15's bodies, measured once. */
  function pens(): readonly (Pen & { readonly id: string })[] {
    if (measured !== undefined) return measured;
    const engine = createTextEngine();
    measured = bodies.flatMap(({ id, xml, attrs, width }) =>
      pensOf(blockOf(xml, attrs, width, engine)).map((pen) => ({ id, ...pen })),
    );
    return measured;
  }

  it('has every piece where the layout set it, as wide as its width in whole layout units', () => {
    expect(pens().length).toBeGreaterThan(900);
    expect(pens().filter((pen) => pen.misplaced > 0 || missized(pen, 'up') > 0)).toEqual([]);
  });

  it.each(['nearest', 'down', 'kept'] as const)(
    'would have a hundred of them another width, were a width taken %s',
    (taken) => {
      expect(pens().filter((pen) => missized(pen, taken) > 0).length).toBeGreaterThan(100);
    },
  );

  it.each([
    ['thaiDist', 'th-TH', 'Tahoma', '\u0e01\u0e35\u0e48\u0e02\u0e33\u0e07\u0e39\u0e01', 3],
    ['dist', 'ko-KR', 'Malgun Gothic', '\u1112\u1161\u11ab\u1100\u116e\u11a8', 1],
  ])('parts %s only between what a browser draws as one', (align, lang, family, text, gaps) => {
    const run = `<a:r><a:rPr lang="${lang}" sz="2000"><a:latin typeface="${family}"/></a:rPr><a:t>${text}</a:t></a:r>`;
    const xml = `<a:p><a:pPr algn="${align}"/>${run}<a:br/>${run}</a:p>`;
    const block = blockOf(xml, '', 400, createTextEngine());
    const [line] = block.lines;
    const [piece] = line?.pieces ?? [];
    expect(line?.widthPt).toBeCloseTo(400, 6);
    expect((piece?.letterSpacingPt ?? 0) * gaps).toBeGreaterThan(300);
    expect(driftsOf(block).filter(({ drift }) => drift > 0)).toEqual([]);
  });

  it.each([
    ['kerned at the size a run is kerned from', 'kern="2000"'],
    ['unkerned below it', 'kern="2100"'],
    ['unkerned where a run says never', 'kern="0"'],
    ['kerned where nothing says', ''],
    ['with a spacing of its own', 'kern="0" spc="300"'],
  ])('is %s', (_, attrs) => {
    const engine = createTextEngine();
    const xml = `<a:p><a:r><a:rPr lang="en-US" sz="2000" ${attrs}/><a:t>AVAWATo</a:t></a:r></a:p>`;
    expect(driftsOf(blockOf(xml, '', 400, engine))).toEqual([{ text: 'AVAWATo', drift: 0 }]);
  });

  it.each([
    'direction: rtl',
    'font-style: italic',
    'font-weight: 900',
    'letter-spacing: 5px',
    'word-spacing: 9px',
  ])('is where it was in a page that says %s', (page) => {
    const xml = '<a:p><a:r><a:rPr lang="en-US" sz="2000"/><a:t>Alpha bravo</a:t></a:r></a:p>';
    expect(driftsOf(blockOf(xml, '', 400, createTextEngine()), page)).toEqual([
      { text: 'Alpha bravo', drift: 0 },
    ]);
  });
});
