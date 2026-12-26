/** The text of every table C10 had PowerPoint draw, as the blocks an HTML layer holds; ADR 0070. */

import { createTextEngine, layoutSheet } from '@pptx-studio/render-svg';
import { describe, expect, it } from 'vitest';

import measured from '../../../../corpus/ground-truth/table-layout.json' with { type: 'json' };
import { slideOf } from '../testing/sheet.js';

import { layerBlocksOf } from './blocks.js';
import { mountTextLayer, type LayerBlock } from './layer.js';

interface Probe {
  readonly id: string;
  readonly xml: string;
  /**
   * A painted cell's grid position, then its left, top, right and bottom in points on the slide.
   */
  readonly cells: readonly (readonly [number, number, number, number, number, number])[];
}

const PROBES = measured.probes as unknown as readonly Probe[];
const SIZE = { widthPt: 960, heightPt: 540 };
/** The export's text is on a 0.12 pt grid. */
const WITHIN = 0.13;

/**
 * What PowerPoint advances a 12-point Courier New character by, in ems (T1), and the face's box.
 */
const ADVANCE = 7.25 / 12;
const engine = createTextEngine({
  measurer: {
    measure: (text: string, { sz }: { sz: number }) => ({
      width: (text.length * ADVANCE * sz) / 100,
    }),
  },
  faceBox: { box: () => ({ ascent: 1705 / 2048, descent: 615 / 2048, ideographic: 0.14 }) },
});

const blocksOf = (shapes: string): readonly LayerBlock[] =>
  layerBlocksOf(layoutSheet(slideOf(shapes), engine), engine);

const DRAWINGML = 'http://schemas.openxmlformats.org/drawingml/2006/main';

/**
 * Every position a probe's markup does not merge away and what its `a:tc` says, which may be
 * nothing.
 */
function writtenIn(xml: string): { row: number; col: number; said: string }[] {
  const { documentElement } = new DOMParser().parseFromString(
    `<x xmlns:a="${DRAWINGML}" xmlns:p="p" xmlns:r="r">${xml}</x>`,
    'application/xml',
  );
  const all = (from: Element, name: string): Element[] => [
    ...from.getElementsByTagNameNS(DRAWINGML, name),
  ];
  const columns = all(documentElement, 'gridCol');
  return all(documentElement, 'tr').flatMap((tr, row) => {
    const cells = all(tr, 'tc');
    return columns.flatMap((_, col) => {
      const tc = cells[col];
      if (tc?.hasAttribute('hMerge') === true || tc?.hasAttribute('vMerge') === true) return [];
      const said = tc === undefined ? [] : all(tc, 't').map(({ textContent }) => textContent);
      return [{ row, col, said: said.join('') }];
    });
  });
}

describe("a table's text, a block to a cell", () => {
  it('is in the order it is read, and each cell’s own is found by its row and column', () => {
    let found = 0;
    for (const { id, xml } of PROBES) {
      const written = writtenIn(xml);
      const layer = mountTextLayer(document.createElement('div'), blocksOf(xml), SIZE);
      const said = [...layer.root.children].map((el) => [
        el.getAttribute('data-text'),
        el.getAttribute('data-cell'),
        el.textContent,
      ]);
      expect(said, id).toEqual(
        written.map(({ row, col, said: text }) => ['2', `${String(row)},${String(col)}`, text]),
      );
      for (const { row, col, said: text } of written) {
        expect(layer.element(2, { row, col })?.textContent, id).toBe(text);
        found += 1;
      }
      expect(layer.element(2), id).toBeNull();
      expect(layer.element(2, { row: 99, col: 0 }), id).toBeNull();
    }
    expect(found).toBeGreaterThan(300);
  });

  it('stands in the box PowerPoint gives the cell', () => {
    let held = 0;
    for (const { id, xml, cells } of PROBES) {
      for (const { cell, leftPt, topPt, widthPt, heightPt } of blocksOf(xml)) {
        const box = cells.find(([row, col]) => row === cell?.row && col === cell.col)?.slice(2);
        if (box === undefined) continue;
        const mine = [leftPt, topPt, leftPt + widthPt, topPt + heightPt];
        const off = Math.max(...mine.map((edge, i) => Math.abs(edge - (box[i] ?? NaN))));
        expect(off, `${id} ${String(cell?.row)},${String(cell?.col)}`).toBeLessThanOrEqual(WITHIN);
        held += 1;
      }
    }
    expect(held).toBeGreaterThan(300);
  });
});

describe("a shape's text beside a table's", () => {
  it('is one block, of no cell, found by the shape alone', () => {
    const [probe] = PROBES;
    const said =
      '<p:sp><p:nvSpPr><p:cNvPr id="3" name="Title"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>' +
      '<a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/>' +
      '<a:p><a:r><a:t>shape</a:t></a:r></a:p></p:txBody></p:sp>';
    const blocks = blocksOf(`${probe?.xml ?? ''}${said}`);
    expect(blocks.map(({ cNvPrId, name, cell }) => [cNvPrId, name, cell])).toEqual([
      [2, 'g-one', { row: 0, col: 0 }],
      [3, 'Title', null],
    ]);
    const layer = mountTextLayer(document.createElement('div'), blocks, SIZE);
    expect(layer.element(3)?.textContent).toBe('shape');
    expect(layer.element(3)?.hasAttribute('data-cell')).toBe(false);
    expect(layer.element(3, { row: 0, col: 0 })).toBeNull();
  });
});
