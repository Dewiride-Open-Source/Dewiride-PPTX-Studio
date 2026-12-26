/** Every table C10 had PowerPoint draw, laid out again from its markup; ADR 0070. */

import { describe, expect, it } from 'vitest';

import { parseListStyle, type Sheet } from '@pptx-studio/model';
import type { FaceBox, RunFont } from '@pptx-studio/text';
import { parseXmlString } from '@pptx-studio/xml';

import measured from '../../../../corpus/ground-truth/table-layout.json' with { type: 'json' };
import { flatten, layoutSheet, type Placed } from '../layout.js';
import { tallyOf } from '../testing/findings.js';
import { slideOf, tableFrameXml } from '../testing/sheet.js';
import { createTextEngine, textBlocksOf, type PlacedText, type TextEngine } from '../text/draw.js';
import { EMU_PER_POINT } from '../transform.js';

import { tableCellAt, type PlacedTable } from './layout.js';

/**
 * What PowerPoint advances a 12-point Courier New character by, in ems (T1), and the face's box.
 */
const ADVANCE = 7.25 / 12;
const COURIER_NEW: FaceBox = { ascent: 1705 / 2048, descent: 615 / 2048, ideographic: 0.14 };

const FACE = {
  measurer: {
    measure: (text: string, { sz }: RunFont) => ({ width: (text.length * ADVANCE * sz) / 100 }),
  },
  faceBox: { box: () => COURIER_NEW },
};
const engine = createTextEngine(FACE);

interface Probe {
  readonly id: string;
  readonly asks: string;
  readonly xml: string;
  /**
   * A painted cell's grid position, then its left, top, right and bottom in points on the slide.
   */
  readonly cells: readonly (readonly [number, number, number, number, number, number])[];
  /** A line's text, where its baseline starts, and its turn in degrees. */
  readonly lines: readonly (readonly [string, number, number, number])[];
}

const PROBES = measured.probes as unknown as readonly Probe[];

/** The export's text is on a 0.12 pt grid. */
const WITHIN = 0.13;
const near = (a: number, b: number): boolean => Math.abs(a - b) <= WITHIN;

/** The table on a slide, or on the slide with this markup, laid out there. */
function placedTable(
  slide: Sheet | string,
  by: TextEngine | null = engine,
): Placed & { readonly table: PlacedTable } {
  const sheet = typeof slide === 'string' ? slideOf(slide) : slide;
  const placed = flatten(layoutSheet(sheet, by)).find(({ table }) => table !== null);
  if (placed?.table == null) throw new Error('the slide holds no table');
  return { ...placed, table: placed.table };
}

/** A slide's table of one row, whose columns are all as wide as this. */
const rowXml = (cells: string, columns: number, wide: number, tall: number): string =>
  tableFrameXml(
    `<a:tbl><a:tblGrid>${`<a:gridCol w="${String(wide)}"/>`.repeat(columns)}</a:tblGrid>` +
      `<a:tr h="${String(tall)}">${cells}</a:tr></a:tbl>`,
  );

type Line = Probe['lines'][number];

/** A block's lines as the export records them: each one's text, and where its baseline starts. */
function linesOf({ block, box }: PlacedText): Line[] {
  const [halfX, halfY] = [box.cx / EMU_PER_POINT / 2, box.cy / EMU_PER_POINT / 2];
  const turn = (block.turnDeg * Math.PI) / 180;
  return block.lines.flatMap(({ pieces, leftPt, baselinePt }): Line[] => {
    const text = pieces.map((piece) => piece.text).join('');
    const [first] = pieces;
    if (first === undefined || text.trimEnd() === '') return [];
    const [dx, dy] = [leftPt + first.leftPt - halfX, baselinePt - first.risePt - halfY];
    return [
      [
        text.trimEnd(),
        box.x / EMU_PER_POINT + halfX + dx * Math.cos(turn) - dy * Math.sin(turn),
        box.y / EMU_PER_POINT + halfY + dx * Math.sin(turn) + dy * Math.cos(turn),
        block.turnDeg,
      ],
    ];
  });
}

/** What of a probe is not drawn where PowerPoint draws it. */
function strayFrom(probe: Probe): readonly string[] {
  const placed = placedTable(probe.xml);
  const out: string[] = [];
  for (const [row, col, ...box] of probe.cells) {
    const cell = placed.table.cells.find((one) => one.row === row && one.col === col);
    const { x = 0, y = 0, cx = 0, cy = 0 } = cell?.box ?? {};
    const [left, top] = [placed.frame.x + x, placed.frame.y + y];
    const mine = [left, top, left + cx, top + cy].map((emu) => emu / EMU_PER_POINT);
    if (!mine.every((value, i) => near(value, box[i] ?? NaN))) {
      out.push(`cell ${String(row)},${String(col)}: ${mine.join(' ')} for ${box.join(' ')}`);
    }
  }
  const drawn = textBlocksOf(placed, engine).flatMap(linesOf);
  for (const [text, x, y, turn] of probe.lines) {
    const at = drawn.findIndex(
      (line) => line[0] === text && near(line[1], x) && near(line[2], y) && line[3] === turn,
    );
    if (at < 0) out.push(`"${text}" at ${String(x)} ${String(y)} @${String(turn)}`);
    else drawn.splice(at, 1);
  }
  return [...out, ...drawn.map((line) => `drawn and never seen: ${line.join(' ')}`)];
}

describe('a table on its grid', () => {
  it.each([...new Set(PROBES.map(({ asks }) => asks))])(
    'is laid out as PowerPoint lays out every probe of "%s"',
    (question) => {
      const probes = PROBES.filter(({ asks }) => asks === question);
      expect(probes.flatMap((probe) => strayFrom(probe).map((s) => `${probe.id}: ${s}`))).toEqual(
        [],
      );
    },
  );

  it('sets the text of a cell as wide as its own columns, wherever they are', () => {
    const cell =
      '<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr sz="1200"/><a:t>one two three four</a:t></a:r>' +
      '</a:p></a:txBody></a:tc>';
    const { table } = placedTable(rowXml(cell.repeat(3), 3, 914400, 1));
    const said = table.cells.map(({ text }) =>
      text?.lines.map(({ pieces }) => pieces.map((piece) => piece.text).join('')),
    );
    expect(said).toEqual(Array.from({ length: 3 }, () => ['one two ', 'three ', 'four']));
  });

  it('is upright and as large as its cells, whatever its frame says', () => {
    const probes = PROBES.filter(({ id, asks }) => asks === 'frame' || id === 'w-span-rtl');
    expect(probes).toHaveLength(7);
    for (const { id, xml, cells } of probes) {
      const { x, y, cx, cy, ...turned } = placedTable(xml).frame;
      expect(turned, id).toEqual({ rot: 0, flipH: false, flipV: false });
      const seen = [
        Math.min(...cells.map((cell) => cell[2])),
        Math.min(...cells.map((cell) => cell[3])),
        Math.max(...cells.map((cell) => cell[4])),
        Math.max(...cells.map((cell) => cell[5])),
      ];
      [x, y, x + cx, y + cy].forEach((side, i) => {
        expect(near(side / EMU_PER_POINT, seen[i] ?? NaN), `${id}, side ${String(i)}`).toBe(true);
      });
    }
  });

  it('sizes the text of a cell by the list style of its own body', () => {
    const heightWith = (body: string): number | undefined => {
      const cell = `<a:tc><a:txBody><a:bodyPr/>${body}</a:txBody></a:tc>`;
      return placedTable(rowXml(cell, 1, 914400, 1)).table.ys.at(-1);
    };
    const listed = '<a:lstStyle><a:lvl1pPr><a:defRPr sz="4000"/></a:lvl1pPr></a:lstStyle><a:p/>';
    expect(heightWith(listed)).toBe(heightWith('<a:p><a:endParaRPr sz="4000"/></a:p>'));
    expect(heightWith(listed)).toBeGreaterThan(heightWith('<a:p/>') ?? NaN);
  });

  it('gives a cell with no text body, or no paragraph in it, the line an empty one has', () => {
    const xmlns = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"';
    const level = (at: number, sz: number): string =>
      `<a:lvl${String(at)}pPr><a:defRPr sz="${String(sz)}"/></a:lvl${String(at)}pPr>`;
    const sizes = parseXmlString(`<x ${xmlns}>${level(1, 1000)}${level(2, 4000)}</x>`).root;
    const other = parseListStyle(sizes, '/ppt/slideMasters/slideMaster1.xml');
    const heightWith = (cell: string): number | undefined => {
      const slide = slideOf(rowXml(cell, 1, 914400, 1));
      if (slide.parent === null) throw new Error('no master');
      const txStyles = { title: undefined, body: undefined, other, node: sizes };
      return placedTable({ ...slide, parent: { ...slide.parent, txStyles } }).table.ys.at(-1);
    };
    const empty = heightWith('<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody></a:tc>');
    expect(empty).toBeLessThan(40 * EMU_PER_POINT);
    expect(heightWith('<a:tc/>')).toBe(empty);
    // PowerPoint writes that paragraph in (C7).
    expect(heightWith('<a:tc><a:txBody><a:bodyPr/></a:txBody></a:tc>')).toBe(empty);
  });

  it('is as small as its cells’ margins let it be', () => {
    const across = '<a:tc gridSpan="3"/><a:tc hMerge="1"/><a:tc hMerge="1"/>';
    const { xs, ys } = placedTable(rowXml(across, 3, 0, 0), null).table;
    // Each column has two points, and the outer ones a tenth of an inch more.
    expect(xs).toEqual([0, 116840, 142240, 259080]);
    expect(ys).toEqual([0, 0]);
    const [unstated, stated] = [
      '',
      '<a:tcPr marL="91440" marT="45720" marR="91440" marB="45720"/>',
    ].map((tcPr) => {
      const cell = `<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody>${tcPr}</a:tc>`;
      return placedTable(rowXml(cell, 1, 0, 0)).table;
    });
    expect([unstated?.xs, unstated?.ys]).toEqual([stated?.xs, stated?.ys]);
  });

  it('has a row no taller for text that runs down it', () => {
    const cell =
      '<a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>down</a:t></a:r></a:p></a:txBody>' +
      '<a:tcPr vert="vert"/></a:tc>';
    expect(placedTable(rowXml(cell, 1, 914400, 0)).table.ys).toEqual([0, 0]);
  });

  it('is laid out in a test’s time at a hundred thousand rows', () => {
    const slide = slideOf(rowXml('<a:tc/>', 1, 914400, 1000));
    const [shape] = slide.shapes;
    const [row] = shape?.table?.rows ?? [];
    if (shape?.table === undefined || row === undefined) throw new Error('no row to repeat');
    const table = { ...shape.table, rows: Array.from({ length: 100_000 }, () => row) };
    const [placed] = flatten(layoutSheet({ ...slide, shapes: [{ ...shape, table }] }, null));
    expect(placed?.table?.ys.at(-1)).toBe(100_000 * 1000);
  });

  it('is told from where every rival reading would lay it out', () => {
    expect(tallyOf(measured.findings)).toEqual({ questions: 17, rivals: 33, open: [] });
  });
});

describe('a cell under a point', () => {
  it('is the one whose box holds it', () => {
    const probe = PROBES.find(({ id }) => id === 'w-span-rtl') as Probe;
    const { table } = placedTable(probe.xml);
    for (const cell of table.cells) {
      const middle = { x: cell.box.x + cell.box.cx / 2, y: cell.box.y + cell.box.cy / 2 };
      expect(tableCellAt(table, middle)).toBe(cell);
      expect(tableCellAt(table, { x: cell.box.x, y: cell.box.y })).toBe(cell);
    }
    expect(tableCellAt(table, { x: -1, y: 0 })).toBeNull();
    expect(tableCellAt(table, { x: table.xs[0] ?? 0, y: 0 })).toBeNull();
  });
});
