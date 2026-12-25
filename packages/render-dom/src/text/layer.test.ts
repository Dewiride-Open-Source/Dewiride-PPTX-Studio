import { parseSheet, parseTheme, type Sheet } from '@pptx-studio/model';
import {
  EMU_PER_POINT,
  createTextEngine,
  layoutSheet,
  layoutText,
  textBlockOf,
  textNodes,
  type Placed,
  type ResolvedFrame,
  type ResolvedParagraph,
  type ResolvedRun,
  type ResolvedText,
  type TextBlock,
} from '@pptx-studio/render-svg';
import { parseXmlString } from '@pptx-studio/xml';
import { afterEach, describe, expect, it } from 'vitest';

import spacing from '../../../../corpus/ground-truth/line-spacing.json' with { type: 'json' };
import { RenderDomError } from '../errors.js';
import { createNode } from '../mount.js';

import { mountTextLayer, type LayerBlock } from './layer.js';

/* -------------------------------------------------------------------------- */
/* one layout, two renderers                                                  */
/* -------------------------------------------------------------------------- */

const FRAME: ResolvedFrame = {
  anchor: 't',
  anchorCtr: false,
  vertical: 'horz',
  wrap: 'square',
  insets: { left: 0, top: 0, right: 0, bottom: 0 },
  columns: 1,
  columnSpacing: 0,
  rtlColumns: false,
  bodyRotation: 0,
  upright: false,
  vertOverflow: 'overflow',
  lnSpcReduction: 0,
  spcFirstLastPara: false,
};

function run(text: string, over: Partial<ResolvedRun> = {}): ResolvedRun {
  return {
    text,
    font: { family: 'Arial', sz: 3200 },
    color: null,
    highlight: null,
    underline: undefined,
    strike: undefined,
    caps: undefined,
    baseline: 0,
    lang: undefined,
    altLang: undefined,
    ...over,
  };
}

function paragraph(
  runs: readonly ResolvedRun[],
  over: Partial<ResolvedParagraph> = {},
): ResolvedParagraph {
  return {
    level: 0,
    align: 'l',
    marginLeft: 0,
    marginRight: 0,
    indent: 0,
    lineSpacing: { kind: 'percent', value: 100000 },
    spaceBefore: { kind: 'points', value: 0 },
    spaceAfter: { kind: 'points', value: 0 },
    tailoring: {},
    segments: [{ runs, mark: runs.at(-1) ?? run('') }],
    bullet: null,
    ...over,
  };
}

function laid(
  paragraphs: readonly ResolvedParagraph[],
  frame: Partial<ResolvedFrame> = {},
): TextBlock {
  const text: ResolvedText = { frame: { ...FRAME, ...frame }, paragraphs };
  return layoutText(text, {
    widthPt: 600,
    heightPt: 240,
    rot: 0,
    flipH: false,
    flipV: false,
    rulesFor: () => ({
      underline: { offset: 0.103, thickness: 0.075 },
      strike: { offset: -0.2595, thickness: 0.05 },
    }),
  });
}

function entry(block: TextBlock, over: Partial<LayerBlock> = {}): LayerBlock {
  return { block, leftPt: 120, topPt: 120, widthPt: 600, heightPt: 240, cNvPrId: 7, ...over };
}

/** The elements that hold a line's text, in the order they are drawn. */
const textIn = (line: Element | null | undefined): HTMLElement[] =>
  [...(line?.querySelectorAll('span') ?? [])].filter(({ textContent }) => textContent !== '');
/** The same of a shape's first line. */
const drawnIn = (shape: Element | null): HTMLElement[] => textIn(shape?.children[0]);

/**
 * Where a browser's pen is before or after an element's text, in CSS pixels from a corner.
 *
 * An empty inline block stands on the baseline and takes no room, so putting one there moves nothing.
 */
function penOf(
  el: HTMLElement | undefined,
  corner: { left: number; top: number },
  place: 'prepend' | 'append' = 'prepend',
): { x: number; y: number } {
  const marker = document.createElement('span');
  marker.style.display = 'inline-block';
  el?.[place](marker);
  const { left, bottom } = marker.getBoundingClientRect();
  marker.remove();
  return { x: left - corner.left, y: bottom - corner.top };
}

/** Chromium lays text out in sixty-fourths of a pixel, and a line has a place for each piece. */
const PEN_DRIFT_PT = 1 / 24;

/** A block mounted at its host's corner and left unturned, so its own points are pixels there. */
function unturned(block: TextBlock, page = host()): { shape: HTMLElement; corner: DOMRect } {
  const layer = mountTextLayer(page, [entry(block, { leftPt: 0, topPt: 0 })], {
    widthPt: 960,
    heightPt: 540,
  });
  const shape = layer.element(7);
  if (shape === null) throw new Error('the block has no line');
  shape.style.transform = 'none';
  return { shape, corner: shape.getBoundingClientRect() };
}

/** How far from its place in the layout a browser starts each piece or upright glyph, and ends it. */
function driftsOf(block: TextBlock, page?: HTMLElement): { text: string; drift: number }[] {
  const { shape, corner } = unturned(block, page);
  return block.lines.flatMap((line, index) => {
    const drawn = textIn(shape.children[index]);
    const wanted = [line.bullet, line.pieces].flatMap((pieces) => [
      ...pieces.flatMap(({ upright }) =>
        upright.map((glyph) => ({
          text: glyph.text,
          from: line.leftPt + glyph.alongPt,
          to: null,
          y: line.topPt + glyph.acrossPt,
        })),
      ),
      ...pieces
        .filter(({ upright }) => upright.length === 0)
        .map(({ text, leftPt, widthPt, risePt }) => ({
          text,
          from: line.leftPt + leftPt,
          to: line.leftPt + leftPt + widthPt,
          y: line.baselinePt - risePt,
        })),
    ]);
    expect(drawn.map(({ textContent }) => textContent)).toEqual(wanted.map(({ text }) => text));
    return wanted.map(({ text, from, to, y }, at) => {
      const start = penOf(drawn[at], corner);
      const end = penOf(drawn[at], corner, 'append');
      const off = [start.x - from, start.y - y, to === null ? 0 : end.x - to];
      return { text, drift: Math.max(...off.map(Math.abs)) };
    });
  });
}

const hosts: HTMLElement[] = [];

function host(): HTMLElement {
  const el = document.createElement('div');
  el.style.position = 'absolute';
  el.style.left = '0';
  el.style.top = '0';
  document.body.appendChild(el);
  hosts.push(el);
  return el;
}

afterEach(() => {
  for (const el of hosts.splice(0)) el.remove();
});

/* -------------------------------------------------------------------------- */

describe('mountTextLayer', () => {
  it('builds one element per shape and one per line', () => {
    const block = laid([paragraph([run('Alpha')]), paragraph([run('bravo')])]);
    const layer = mountTextLayer(host(), [entry(block)], { widthPt: 960, heightPt: 540 });
    const shape = layer.element(7);
    expect(shape).not.toBeNull();
    expect(shape?.children.length).toBe(2);
    expect(layer.element(8)).toBeNull();
  });

  it('is inert to the pointer unless asked otherwise', () => {
    const block = laid([paragraph([run('Alpha')])]);
    const el = host();
    expect(
      mountTextLayer(el, [entry(block)], { widthPt: 960, heightPt: 540 }).root.style.pointerEvents,
    ).toBe('none');
    expect(
      mountTextLayer(el, [entry(block)], { widthPt: 960, heightPt: 540 }, { interactive: true })
        .root.style.pointerEvents,
    ).toBe('auto');
  });

  it('zooms with one transform and never a re-layout', () => {
    const block = laid([paragraph([run('Alpha')])]);
    const layer = mountTextLayer(host(), [entry(block)], { widthPt: 960, heightPt: 540 });
    const before = layer.element(7)?.getBoundingClientRect().width ?? 0;
    layer.resize(2);
    expect(layer.root.style.transform).toBe('scale(2)');
    expect(layer.element(7)?.getBoundingClientRect().width).toBeCloseTo(before * 2, 6);
  });

  it('turns the shape rather than the glyphs', () => {
    const block = laid([paragraph([run('Alpha')])]);
    const flipped = layoutText(
      { frame: FRAME, paragraphs: [paragraph([run('Alpha')])] },
      {
        widthPt: 600,
        heightPt: 240,
        rot: 0,
        flipH: true,
        flipV: true,
        rulesFor: () => ({
          underline: { offset: 0.103, thickness: 0.075 },
          strike: { offset: -0.2595, thickness: 0.05 },
        }),
      },
    );
    const layer = mountTextLayer(host(), [entry(block), entry(flipped, { cNvPrId: 8 })], {
      widthPt: 960,
      heightPt: 540,
    });
    expect(layer.element(7)?.style.transform).toBe('');
    expect(layer.element(8)?.style.transform).toBe('rotate(180deg)');
    expect(layer.element(8)?.style.transform).not.toContain('scale');
  });

  it('holds the text as real nodes, which is the point of the layer', () => {
    const block = laid([paragraph([run('Alpha bravo')])]);
    const layer = mountTextLayer(host(), [entry(block)], { widthPt: 960, heightPt: 540 });
    expect(layer.element(7)?.textContent).toBe('Alpha bravo');
    const range = document.createRange();
    range.selectNodeContents(layer.element(7) as Node);
    expect(range.toString()).toBe('Alpha bravo');
  });

  it('lifts a superscript and lowers a subscript', () => {
    const block = laid([
      paragraph([run('x'), run('2', { baseline: 30000 }), run('y', { baseline: -25000 })]),
    ]);
    const layer = mountTextLayer(host(), [entry(block)], { widthPt: 960, heightPt: 540 });
    const spans = drawnIn(layer.element(7));
    expect(Number.parseFloat(spans[1]?.style.top ?? '0')).toBeLessThan(0);
    expect(Number.parseFloat(spans[2]?.style.top ?? '0')).toBeGreaterThan(0);
    expect(spans[0]?.style.top).toBe('');
  });

  it("writes a run's colour, rather than inheriting one", () => {
    const block = laid([paragraph([run('a', { color: { r: 192 / 255, g: 0, b: 0, a: 1 } })])]);
    const layer = mountTextLayer(host(), [entry(block)], { widthPt: 960, heightPt: 540 });
    expect(drawnIn(layer.element(7))[0]?.style.color).toBe('rgb(192, 0, 0)');
  });

  it('unmounts without leaving anything behind', () => {
    const el = host();
    const layer = mountTextLayer(el, [entry(laid([paragraph([run('a')])]))], {
      widthPt: 960,
      heightPt: 540,
    });
    layer.unmount();
    expect(el.children.length).toBe(0);
  });

  it('refuses a host that is not an element', () => {
    expect(() =>
      mountTextLayer(null as unknown as Element, [], { widthPt: 960, heightPt: 540 }),
    ).toThrow(RenderDomError);
  });

  it('draws a rule as the SVG does, not as text-decoration', () => {
    // Chromium's own `text-decoration` is 0 of 16 against PowerPoint on both
    // the offset and the thickness, so the rule is geometry.
    const block = laid([
      paragraph([run('Alpha', { underline: 'sng' })]),
      paragraph([run('bravo'), run('charlie', { underline: 'sng' })]),
    ]);
    const layer = mountTextLayer(host(), [entry(block)], { widthPt: 960, heightPt: 540 });
    const shape = layer.element(7) as HTMLElement;
    const corner = shape.getBoundingClientRect();
    block.lines.forEach((line, index) => {
      const el = shape.children[index] as HTMLElement;
      expect(el.style.textDecoration).toBe('');
      const drawn = [...el.querySelectorAll('rect')].map((rect) => rect.getBoundingClientRect());
      const [rule] = line.rules;
      expect(drawn.map(({ left, top }) => [left - corner.left, top - corner.top])).toEqual([
        [
          expect.closeTo(line.leftPt + (rule?.leftPt ?? NaN), 1),
          expect.closeTo(line.baselinePt + (rule?.topPt ?? NaN), 1),
        ],
      ]);
      expect(drawn.map(({ width, height }) => [width, height])).toEqual([
        [expect.closeTo(rule?.widthPt ?? NaN, 1), expect.closeTo(0.075 * 32, 2)],
      ]);
    });
  });
});

/* -------------------------------------------------------------------------- */
/* the sub-phase's own verification                                            */
/* -------------------------------------------------------------------------- */

describe('the two renderers agree on line boxes', () => {
  const cases: readonly { name: string; paragraphs: readonly ResolvedParagraph[] }[] = [
    { name: 'one line', paragraphs: [paragraph([run('Alpha bravo')])] },
    {
      name: 'two paragraphs of different sizes',
      paragraphs: [
        paragraph([run('Alpha', { font: { family: 'Arial', sz: 1800 } })]),
        paragraph([run('bravo', { font: { family: 'Arial', sz: 4400 } })]),
      ],
    },
    {
      name: 'a line holding two sizes',
      paragraphs: [
        paragraph([
          run('Alpha', { font: { family: 'Arial', sz: 1800 } }),
          run('bravo', { font: { family: 'Arial', sz: 4400 } }),
        ]),
      ],
    },
    {
      name: 'a wrapped paragraph',
      paragraphs: [
        paragraph([run('Alpha bravo charlie delta echo foxtrot golf hotel india juliet kilo')]),
      ],
    },
    {
      name: 'a face that is not the default',
      paragraphs: [paragraph([run('Alpha', { font: { family: 'Georgia', sz: 3600 } })])],
    },
    {
      name: "text smaller than the page's own",
      paragraphs: [paragraph([run('Alpha', { font: { family: 'Courier New', sz: 100 } })])],
    },
    ...[40, 80, 150, 250].map((pct) => ({
      name: `two faces of unlike shape at ${String(pct)}%`,
      paragraphs: [
        paragraph(
          [
            run('Alpha', { font: { family: 'Georgia', sz: 2400 } }),
            run('bravo', { font: { family: 'Courier New', sz: 4000 } }),
          ],
          { lineSpacing: { kind: 'percent', value: pct * 1000 } },
        ),
      ],
    })),
  ];

  it.each(cases)('$name', ({ paragraphs }) => {
    const block = laid(paragraphs);
    expect(block.lines.length).toBeGreaterThan(0);

    // The SVG renderer places the line once, at `x` and `y` on a `<text>`.
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    svg.append(
      createNode(document, textNodes(block, { x: 0, y: 0, cx: 7620000, cy: 3048000 })[0]!),
    );
    const texts = [...svg.querySelectorAll('text')];
    expect(texts.length).toBe(block.lines.length);

    const { shape, corner } = unturned(block);
    const lines = [...shape.children];
    expect(lines.length).toBe(block.lines.length);

    block.lines.forEach((line, index) => {
      const svgLine = texts[index];
      expect(Number(svgLine?.getAttribute('y')), `svg line ${String(index)}`).toBeCloseTo(
        line.baselinePt,
        3,
      );
      expect(Number(svgLine?.getAttribute('x')), `svg line ${String(index)}`).toBeCloseTo(
        line.leftPt,
        3,
      );
      const html = lines[index]!;
      const top = html.getBoundingClientRect().top - corner.top;
      expect(top, `html top ${String(index)}`).toBeCloseTo(line.topPt, 1);
      const drift = penOf(textIn(html)[0], corner).y - line.baselinePt;
      expect(Math.abs(drift), `html baseline ${String(index)}`).toBeLessThanOrEqual(PEN_DRIFT_PT);
    });
  });
});

/* -------------------------------------------------------------------------- */
/* the browser's own pen                                                      */
/* -------------------------------------------------------------------------- */

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';
const TREE =
  '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>';
const ACCENTS = ['accent1', 'accent2', 'accent3', 'accent4', 'accent5', 'accent6'];
const LINKS = [...ACCENTS, 'hlink', 'folHlink'];
const FONT = '<a:latin typeface="Arial"/><a:ea typeface=""/><a:cs typeface=""/>';

/** What a slide with nothing of its own inherits from. */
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
};

/** The block of a text box 200 points wide unless said, set in the browser's own faces. */
function blockOf(paragraphs: string, attrs = '', width = 200): TextBlock {
  const slide = parseXmlString(
    `<p:sld ${NS}><p:cSld>${TREE}<p:sp><p:nvSpPr><p:cNvPr id="2" name=""/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${String(width * EMU_PER_POINT)}" cy="${String(500 * EMU_PER_POINT)}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
      `<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" ${attrs}/><a:lstStyle/>${paragraphs}</p:txBody>` +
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
const engine = createTextEngine();

describe('a line as a browser draws it', () => {
  it('has every piece of the bodies of T15 where the layout set it', () => {
    const page = host();
    const drifts = spacing.bodies.flatMap(({ id, xml, attrs, width }) =>
      driftsOf(blockOf(xml, attrs, width), page).map((piece) => ({ id, ...piece })),
    );
    expect(drifts.length).toBeGreaterThan(900);
    expect(drifts.filter(({ drift }) => drift > PEN_DRIFT_PT)).toEqual([]);
  });

  it.each(['kern="2000"', 'kern="2100"', 'kern="0"'])('has a run of %s as wide as set', (kern) => {
    const xml = `<a:p><a:r><a:rPr lang="en-US" sz="2000" ${kern}/><a:t>AVAWATo</a:t></a:r></a:p>`;
    expect(driftsOf(blockOf(xml, '', 400))).toEqual([
      { text: 'AVAWATo', drift: expect.closeTo(0, 1) as number },
    ]);
  });
});

/* -------------------------------------------------------------------------- */
/* one picture                                                                */
/* -------------------------------------------------------------------------- */

const PICTURE = { width: 600, height: 550 };
const SVG_XMLNS = 'xmlns="http://www.w3.org/2000/svg"';

/** What a browser paints for some markup that stands 60 pixels in and 20 down, on white. */
async function pictureOf(markup: string): Promise<ImageData> {
  const { width, height } = PICTURE;
  const image = new Image();
  image.src = `data:image/svg+xml,${encodeURIComponent(
    `<svg ${SVG_XMLNS} width="${String(width)}" height="${String(height)}">${markup}</svg>`,
  )}`;
  await image.decode();
  const canvas = document.createElement('canvas');
  Object.assign(canvas, PICTURE);
  const context = canvas.getContext('2d', { willReadFrequently: true });
  if (context === null) throw new Error('no 2d context');
  context.fillStyle = '#FFFFFF';
  context.fillRect(0, 0, width, height);
  context.drawImage(image, 0, 0);
  return context.getImageData(0, 0, width, height);
}

/** Between what half a pixel's shift of a solid edge moves such an average by, 43, and a whole one's, 85. */
const APART = 64;

/** How many pixels two pictures differ in, each averaged with its neighbours: Linux draws a turned glyph on the half pixel. */
function unlike({ data: a }: ImageData, { data: b }: ImageData): number {
  const near = [-1, 0, 1].flatMap((dy) => [-1, 0, 1].map((dx) => 4 * (dy * PICTURE.width + dx)));
  let count = 0;
  for (let i = 0; i < a.length; i += 4) {
    if (a[i] === b[i] && a[i + 1] === b[i + 1] && a[i + 2] === b[i + 2]) continue;
    const apart = [i, i + 1, i + 2].map((at) =>
      near.reduce((sum, step) => sum + (a[at + step] ?? 255) - (b[at + step] ?? 255), 0),
    );
    if (Math.max(...apart.map(Math.abs)) / near.length > APART) count += 1;
  }
  return count;
}

/** The unlike pixels of one block drawn by both renderers, and how many the SVG inks at all. */
async function picturesOf(
  block: TextBlock,
  widthPt: number,
): Promise<[off: number, inked: number]> {
  const layer = mountTextLayer(
    host(),
    [entry(block, { leftPt: 60, topPt: 20, widthPt, heightPt: 500 })],
    {
      widthPt: PICTURE.width,
      heightPt: PICTURE.height,
    },
  );
  const xml = new XMLSerializer();
  const [group] = textNodes(block, {
    x: 60 * EMU_PER_POINT,
    y: 20 * EMU_PER_POINT,
    cx: widthPt * EMU_PER_POINT,
    cy: 500 * EMU_PER_POINT,
  });
  const [svg, html] = await Promise.all([
    pictureOf(
      `<g transform="scale(${String(1 / EMU_PER_POINT)})">${xml.serializeToString(createNode(document, group!))}</g>`,
    ),
    pictureOf(
      `<foreignObject width="100%" height="100%">${xml.serializeToString(layer.root)}</foreignObject>`,
    ),
  ]);
  let inked = 0;
  for (let i = 0; i < svg.data.length; i += 4) if ((svg.data[i + 2] ?? 0) < 200) inked += 1;
  return [unlike(svg, html), inked];
}

describe('one picture from either renderer', () => {
  it.each(['lit', 'ruled', 'columnLit', 'columnRuled'])('of each %s body of T15', async (kind) => {
    const bodies = spacing.bodies.filter(({ asks }) => asks === kind);
    expect(bodies.length).toBeGreaterThan(18);
    for (const { id, xml, attrs, width } of bodies) {
      const [off, inked] = await picturesOf(blockOf(xml, attrs, width), width);
      expect(inked, id).toBeGreaterThan(100);
      expect(off, id).toBeLessThan(5);
    }
  });

  it.each([
    ...['sng', 'dbl', 'heavy', 'dotted', 'dottedHeavy', 'dash', 'dashHeavy', 'dashLong'],
    ...['dashLongHeavy', 'dotDash', 'dotDashHeavy', 'dotDotDash', 'dotDotDashHeavy'],
    ...['wavy', 'wavyHeavy', 'wavyDbl'],
  ])('of u="%s"', async (underline) => {
    const xml = `<a:p><a:r><a:rPr lang="en-US" sz="4800" u="${underline}"/><a:t>Alpha</a:t></a:r></a:p>`;
    const [off, inked] = await picturesOf(blockOf(xml), 200);
    expect(inked).toBeGreaterThan(100);
    expect(off).toBeLessThan(5);
  });

  it('of a rule over glyphs that have colours of their own', async () => {
    const xml =
      '<a:p><a:r><a:rPr lang="en-US" sz="4800" strike="dblStrike"/><a:t>🟥🟥</a:t></a:r></a:p>';
    const [off, inked] = await picturesOf(blockOf(xml), 200);
    expect(inked).toBeGreaterThan(100);
    expect(off).toBeLessThan(5);
  });
});

describe('a face taller than its line', () => {
  it.each([1, 20, 40])('moves no baseline, at %d%% of a line', (pct) => {
    const lineSpacing = { kind: 'percent', value: pct * 1000 } as const;
    const block = laid([
      paragraph([run('Alpha', { font: { family: 'Courier New', sz: 6000 } }), run('bravo')], {
        lineSpacing,
      }),
      paragraph([run('Alpha')], { lineSpacing }),
    ]);
    expect(driftsOf(block).filter(({ drift }) => drift > PEN_DRIFT_PT)).toEqual([]);
  });

  it.each([800, 1800, 6000, 12800])('nor does a bullet, at %d hundredths of a point', (sz) => {
    const block = laid([
      paragraph([run('Alpha', { font: { family: 'Georgia', sz: 3600 } })], {
        marginLeft: 36,
        indent: -36,
        lineSpacing: { kind: 'percent', value: 150000 },
        bullet: {
          kind: 'text',
          text: '•',
          typeface: 'Courier New',
          sz,
          color: { r: 0, g: 0, b: 0, a: 1 },
        },
      }),
    ]);
    const drifts = driftsOf(block);
    // It takes no room from the text: each starts where the layout starts it.
    expect(drifts.map(({ text }) => text)).toEqual(['•', 'Alpha']);
    expect(drifts.filter(({ drift }) => drift > PEN_DRIFT_PT)).toEqual([]);
  });
});

describe("a page's own text", () => {
  const PAGE =
    'font: italic 900 40px/3 serif; letter-spacing: 7px; word-spacing: 11px; text-align: right;' +
    'text-indent: 30px; text-transform: uppercase; direction: rtl; font-variant: small-caps';

  it.each(['font-size: 4px', 'font-size: 96px', PAGE])('moves nothing, set in %s', (css) => {
    const block = laid([paragraph([run('Alpha bravo', { font: { family: 'Arial', sz: 500 } })])]);
    const page = host();
    page.style.cssText += css;
    expect(driftsOf(block, page)).toEqual([
      { text: 'Alpha bravo', drift: expect.closeTo(0, 1) as number },
    ]);
  });

  it('still colours text that names no colour, and hides what the page hides', () => {
    const page = host();
    page.style.color = 'rgb(1, 2, 3)';
    page.style.visibility = 'hidden';
    const { shape } = unturned(laid([paragraph([run('Alpha')])]), page);
    const drawn = getComputedStyle(drawnIn(shape)[0] as Element);
    expect([drawn.color, drawn.visibility]).toEqual(['rgb(1, 2, 3)', 'hidden']);
  });
});

/* -------------------------------------------------------------------------- */
/* upright East Asian glyphs, in both renderers                               */
/* -------------------------------------------------------------------------- */

describe('an eaVert frame, in the HTML layer', () => {
  const CJK = '日本語';

  it('centres a bullet and the text beside it by their own sizes, as the layout does', () => {
    const block = laid(
      [
        paragraph([run('Alpha', { font: { family: 'Georgia', sz: 3600 } })], {
          marginLeft: 72,
          indent: -72,
          bullet: {
            kind: 'text',
            text: '•',
            typeface: 'Courier New',
            sz: 1200,
            color: { r: 0, g: 0, b: 0, a: 1 },
          },
        }),
      ],
      { vertical: 'eaVert' },
    );
    const line = block.lines[0]!;
    const pieces = [...line.bullet, ...line.pieces];
    expect(new Set(pieces.map(({ risePt }) => Math.round(risePt))).size).toBe(2);
    const drifts = driftsOf(block);
    expect(drifts.map(({ text }) => text)).toEqual(['•', 'Alpha']);
    expect(drifts.filter(({ drift }) => drift > PEN_DRIFT_PT)).toEqual([]);
  });

  function upright(vertical: ResolvedFrame['vertical']): TextBlock {
    return laid([paragraph([run(CJK, { font: { family: 'Yu Gothic', sz: 3200 } })])], {
      vertical,
      insets: { left: 0, top: 0, right: 0, bottom: 0 },
      wrap: 'none',
    });
  }

  it('draws one element per glyph, not one per piece, each from its own pen', () => {
    const drifts = driftsOf(upright('eaVert'));
    expect(drifts.map(({ text }) => text)).toStrictEqual([...CJK]);
    expect(drifts.filter(({ drift }) => drift > PEN_DRIFT_PT)).toEqual([]);
  });

  it('turns each glyph a quarter back out of the line', () => {
    const { shape } = unturned(upright('eaVert'));
    for (const glyph of drawnIn(shape)) {
      // Drawn upwards from its pen: as tall as its advance, and to the left of it.
      const { width, height } = glyph.getBoundingClientRect();
      expect(height).toBeCloseTo(32, 0);
      expect(width).toBeGreaterThan(0);
      expect(glyph.parentElement?.style.transform).toBe('rotate(-90deg)');
    }
  });

  it('leaves a vert frame flowing, one element per piece', () => {
    const layer = mountTextLayer(host(), [entry(upright('vert'))], {
      widthPt: 960,
      heightPt: 540,
    });
    expect(drawnIn(layer.element(7)).map((el) => el.textContent)).toStrictEqual([CJK]);
  });
});

describe('a WordArt column, in the HTML layer', () => {
  const LATIN = 'Wxyz';

  function stacked(vertical: ResolvedFrame['vertical']): TextBlock {
    return laid([paragraph([run(LATIN, { font: { family: 'Arial', sz: 2800 } })])], {
      vertical,
      insets: { left: 0, top: 0, right: 0, bottom: 0 },
      wrap: 'none',
    });
  }

  it.each(['wordArtVert', 'wordArtVertRtl'] as const)('stacks %s glyph by glyph', (vertical) => {
    const drifts = driftsOf(stacked(vertical));
    expect(drifts.map(({ text }) => text)).toStrictEqual([...LATIN]);
    expect(drifts.filter(({ drift }) => drift > PEN_DRIFT_PT)).toEqual([]);
  });
});
