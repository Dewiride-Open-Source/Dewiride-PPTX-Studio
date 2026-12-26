/** Every table C11 had PowerPoint paint, painted again from its markup; ADR 0070. */

import { parseTableStyleList, type Sheet } from '@pptx-studio/model';
import { parseXmlString } from '@pptx-studio/xml';
import { describe, expect, it } from 'vitest';

import styles from '../../../../corpus/ground-truth/table-styles.json' with { type: 'json' };
import lines from '../../../../corpus/ground-truth/table-borders/lines.json' with { type: 'json' };
import order from '../../../../corpus/ground-truth/table-borders/order.json' with { type: 'json' };
import { renderSlide, slideNode } from '../slide.js';
import {
  alike,
  FigureReader,
  flatEnd,
  RAMP,
  RAMP_DOWN,
  type Figure,
  type Point,
  type StrokeEnd,
} from '../testing/figures.js';
import { tallyOf, type Finding } from '../testing/findings.js';
import { slideOf, tableFrameXml } from '../testing/sheet.js';
import { EMU_PER_POINT } from '../transform.js';

interface Probe {
  readonly id: string;
  readonly asks: string;
  readonly xml: string;
  /** In painting order: a colour and its corners' coordinates, or a text alone. */
  readonly painted: readonly (readonly [string, ...number[]])[];
}

const PROBES = [lines, order].flatMap(({ probes }) => probes as unknown as readonly Probe[]);
const SLIDE = { cx: 12192000, cy: 6858000 };

/** The export draws on a 0.12 pt grid, and a clip lets a ramp's strips reach a step past it. */
const withinOf = (ink: string): number => ([RAMP, RAMP_DOWN].includes(ink) ? 0.25 : 0.13);

const engine = {
  measurer: { measure: (text: string) => ({ width: text.length * 5 }) },
  faceBox: { box: () => ({ ascent: 0.8, descent: 0.2, ideographic: 0.1 }) },
};

/** The box round a stroke's end, which is how the fixture holds a round cap. */
const boxed = (end: StrokeEnd): readonly Point[] => flatEnd(end, end.round ? end.half : 0);

/** What a slide's table paints here, in points on the slide. */
function paintedOf(slide: Sheet): Figure[] {
  const { node } = slideNode(slide, SLIDE, { idPrefix: 't', text: engine });
  const points = (value: number): number => value / EMU_PER_POINT;
  return new FigureReader(node, boxed)
    .figures(node)
    .map(({ ink, corners }) => ({ ink, corners: corners.map(([x, y]) => [points(x), points(y)]) }));
}

/** What a table of one row paints in a style of its file's that has these parts. */
function paintedIn(parts: string, { columns = 1, flags = '' } = {}): Figure[] {
  const id = '{00000000-0000-0000-0000-0000000000A1}';
  const slide = slideOf(
    tableFrameXml(
      `<a:tbl><a:tblPr${flags}><a:tableStyleId>${id}</a:tableStyleId></a:tblPr>` +
        `<a:tblGrid>${'<a:gridCol w="914400"/>'.repeat(columns)}</a:tblGrid>` +
        `<a:tr h="457200">${'<a:tc/>'.repeat(columns)}</a:tr></a:tbl>`,
    ),
  );
  const { root } = parseXmlString(
    '<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="">' +
      `<a:tblStyle styleId="${id}" styleName="its own">${parts}</a:tblStyle></a:tblStyleLst>`,
  );
  const list = parseTableStyleList(root, '/ppt/tableStyles.xml');
  return paintedOf({ ...slide, tableStyles: new Map(list.map((one) => [one.id, one])) });
}

/** A part of a style whose cells have the theme's line of that index on those sides. */
function linedPart(part: string, sides: readonly string[], idx: number, color: string): string {
  const line = `<a:lnRef idx="${String(idx)}"><a:schemeClr val="${color}"/></a:lnRef>`;
  const borders = sides.map((side) => `<a:${side}>${line}</a:${side}>`).join('');
  return `<a:${part}><a:tcStyle><a:tcBdr>${borders}</a:tcBdr></a:tcStyle></a:${part}>`;
}

/* -------------------------------------------------------------------------- */
/* comparing                                                                  */
/* -------------------------------------------------------------------------- */

const figureOf = ([ink, ...at]: Probe['painted'][number]): Figure => ({
  ink,
  corners: at.flatMap((x, i): Point[] => (i % 2 === 0 ? [[x, at[i + 1] ?? NaN]] : [])),
});

/** Neighbours of one ink as one group, whose own order no picture shows. */
function grouped(figures: readonly Figure[]): Figure[][] {
  const out: Figure[][] = [];
  for (const figure of figures) {
    const last = out.at(-1);
    if (last?.[0]?.ink === figure.ink) last.push(figure);
    else out.push([figure]);
  }
  return out;
}

const told = ({ ink, corners }: Figure): string =>
  [ink, ...corners.map((corner) => corner.map((value) => value.toFixed(2)).join(','))].join(' ');

/** What of a probe is not painted as PowerPoint paints it. */
function strayFrom({ xml, painted }: Probe): string[] {
  const [theirs, mine] = [grouped(painted.map(figureOf)), grouped(paintedOf(slideOf(xml)))];
  const inks = (groups: readonly Figure[][]): string => groups.map(([one]) => one?.ink).join(' ');
  if (inks(theirs) !== inks(mine)) return [`${inks(mine)} for ${inks(theirs)}`];
  return theirs.flatMap((group, i) => {
    const left = [...(mine[i] ?? [])];
    const missing = group.filter((figure) => {
      const at = left.findIndex((one) => alike(one, figure, withinOf(figure.ink)));
      if (at >= 0) left.splice(at, 1);
      return at < 0;
    });
    return [
      ...missing.map((figure) => `missing ${told(figure)}`),
      ...left.map((figure) => `painted and never seen ${told(figure)}`),
    ];
  });
}

describe("a table's paint", () => {
  it.each([...new Set(PROBES.map(({ asks }) => asks))])(
    'is what PowerPoint paints of every probe of "%s", in its order',
    (question) => {
      const stray = PROBES.filter(({ asks }) => asks === question).flatMap((probe) =>
        strayFrom(probe).map((one) => `${probe.id}: ${one}`),
      );
      expect(stray).toEqual([]);
    },
  );

  it('is in the style its file defines, and a black grid where the file defines none (C8)', () => {
    const probe = styles.probes.find(({ id }) => id === 'custom-X');
    const [table] = probe?.tables ?? [];
    if (probe === undefined || table === undefined) throw new Error('no custom-X');
    const slide = slideOf(
      tableFrameXml(
        `<a:tbl>${table.tblPr ?? ''}<a:tblGrid><a:gridCol w="914400"/></a:tblGrid>` +
          '<a:tr h="457200"><a:tc><a:tcPr/></a:tc></a:tr></a:tbl>',
      ),
    );
    const list = parseTableStyleList(
      parseXmlString(probe.part.xml ?? '').root,
      '/ppt/tableStyles.xml',
    );
    const inks = (tableStyles: Sheet['tableStyles']): string[] => [
      ...new Set(paintedOf({ ...slide, tableStyles }).map(({ ink }) => ink)),
    ];
    expect(inks(new Map(list.map((style) => [style.id, style])))).toEqual([table.drawn.flat]);
    expect(inks(new Map())).toEqual(['000000']);
  });

  it("has no line where its style takes the theme's line 0 (ECMA-376 20.1.4.2.19)", () => {
    const paintedWith = (idx: number): Figure[] =>
      paintedIn(linedPart('wholeTbl', ['left', 'right', 'top', 'bottom'], idx, 'accent1'));
    expect(paintedWith(1)).toHaveLength(4);
    expect(paintedWith(0)).toEqual([]);
  });

  it("has a line for each of two neighbours that take the theme's in other colours", () => {
    const inksWith = (first: string): string[] =>
      paintedIn(
        linedPart('wholeTbl', ['top'], 1, 'accent1') + linedPart('firstCol', ['top'], 1, first),
        { columns: 2, flags: ' firstCol="1"' },
      ).map(({ ink }) => ink);
    expect(inksWith('accent1')).toEqual(['4472C4']);
    expect(inksWith('accent2').toSorted()).toEqual(['4472C4', 'ED7D31']);
  });

  it("writes a cell's text in the weight and the colour of its style", () => {
    const row = (text: string): string =>
      `<a:tr h="457200"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p>` +
      '</a:txBody></a:tc></a:tr>';
    const xml = tableFrameXml(
      '<a:tbl><a:tblPr firstRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}' +
        '</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="914400"/></a:tblGrid>' +
        `${row('head')}${row('body')}</a:tbl>`,
    );
    const said = renderSlide(slideOf(xml), SLIDE, { text: engine }).match(/<tspan [^>]*>\w+/g);
    const [head = '', body = ''] = said ?? [];
    expect(said).toHaveLength(2);
    expect(head).toMatch(/font-weight="bold" fill="#FFFFFF"[^>]*>head$/);
    expect(body).toMatch(/fill="#000000"[^>]*>body$/);
    expect(body).not.toContain('font-weight');
  });

  it('is filled to whole pixels, and says which of its nodes are for one scale alone', () => {
    const ink = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
    const xml = tableFrameXml(
      '<a:tbl><a:tblGrid><a:gridCol w="914400"/></a:tblGrid><a:tr h="457200"><a:tc><a:tcPr>' +
        `<a:lnR w="25400">${ink('112233')}<a:prstDash val="dash"/></a:lnR>${ink('445566')}` +
        '</a:tcPr></a:tc></a:tr></a:tbl>',
    );
    const nodesAt = (size: { width?: number; height?: number }): readonly string[] =>
      renderSlide(slideOf(xml), SLIDE, size).match(/<(rect|path) [^>]*>/g) ?? [];
    const [named, unnamed] = [nodesAt({ width: 960, height: 540 }), nodesAt({})];
    // The cell, three borders that are filled and a dashed one that is stroked.
    for (const nodes of [named, unnamed]) {
      expect(nodes).toHaveLength(5);
      expect(nodes.filter((node) => node.includes(' stroke-dasharray='))).toHaveLength(1);
      expect(nodes.filter((node) => node.includes(' shape-rendering="crispEdges"'))).toEqual(
        nodes.filter((node) => node.startsWith('<rect ')),
      );
    }
    expect(named.filter((node) => !node.includes(' data-device=""'))).toEqual([]);
    expect(unnamed.filter((node) => node.includes(' data-device='))).toEqual([]);
  });

  it("says of a text which shape it is, and which cell's", () => {
    const table =
      '<a:tbl><a:tblGrid><a:gridCol w="914400"/></a:tblGrid><a:tr h="457200"><a:tc><a:txBody>' +
      '<a:bodyPr/><a:p><a:r><a:t>one</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl>';
    const said = (xml: string): string | undefined =>
      /<g data-text="[^"]*"(?: data-[a-z]+="[^"]*")*/.exec(
        renderSlide(slideOf(xml), SLIDE, { text: engine }),
      )?.[0];
    const frame = tableFrameXml(table);
    expect(said(frame)).toBe('<g data-text="2" data-cell="0,0" data-name="table"');
    expect(said(frame.replace(' name="table"', ' name=""'))).toBe(
      '<g data-text="2" data-cell="0,0"',
    );
  });

  it('is told from what every rival reading would paint', () => {
    const findings = [lines, order].flatMap((one) => one.findings as readonly Finding[]);
    expect(tallyOf(findings)).toEqual({ questions: 17, rivals: 52, open: [] });
  });
});
