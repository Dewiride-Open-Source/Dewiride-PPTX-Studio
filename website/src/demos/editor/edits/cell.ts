/** A table's cell found by its place, so that what is planned for a shape can be planned for it. */

import { tableGrid, type GridCell, type Shape, type TableRow } from '@pptx-studio/model';
import { newAttribute, newElement, type XElement, type XmlEdit } from '@pptx-studio/xml';

import { NotEditable, appended, drawingPrefix, qn, type Plan } from './plan.ts';
import { blankBody } from './text.ts';

/** A position of a table's grid, from zero; of a merged cell, the first it covers. */
export interface CellPlace {
  readonly row: number;
  readonly col: number;
}

/** What a cell that is not written says of the merge it is under, if any (C14, `short`). */
function merging({ row, col, cols }: GridCell, at: CellPlace): Readonly<Record<string, string>> {
  if (row === at.row) return {};
  if (col < at.col) return { hMerge: '1', vMerge: '1' };
  return { ...(cols > 1 ? { gridSpan: String(cols) } : {}), vMerge: '1' };
}

/** A span that ends where its row does, said to be no wider: it would go on over what is added. */
const cutShort = ({ cells }: TableRow, places: readonly GridCell[]): readonly XmlEdit[] =>
  cells.flatMap(({ node, gridSpan }, at): XmlEdit[] => {
    const place = places[at];
    if (place?.cell?.node !== node || place.col + place.cols !== cells.length) return [];
    if (gridSpan <= place.cols) return [];
    const wide = { element: node, qname: 'gridSpan' };
    return place.cols === 1
      ? [{ kind: 'removeAttribute', ...wide }]
      : [{ kind: 'setAttribute', ...wide, value: String(place.cols) }];
  });

/** The cells a row is without, written blank as PowerPoint writes them. */
function* completed(line: TableRow, row: number, places: readonly GridCell[]): Plan<XElement[]> {
  const a = drawingPrefix(line.node);
  const written = line.cells.length;
  const cells = places.slice(written).map((place, i) => {
    const said = Object.entries(merging(place, { row, col: written + i }));
    return newElement(
      qn(a, 'tc'),
      said.map(([name, value]) => newAttribute(name, value)),
      [blankBody(a), newElement(qn(a, 'tcPr'))],
    );
  });
  yield cutShort(line, places);
  yield appended(line.node, cells);
  return cells;
}

/** A plan for one cell of a table; a row that ends before it has the rest written first. */
export function* planInCell(
  { table }: Shape,
  { row, col }: CellPlace,
  plan: (cell: XElement) => Plan,
): Plan {
  if (table === undefined) throw new NotEditable('This frame holds no table.');
  const line = table.rows[row];
  if (line === undefined) throw new NotEditable('This table has no such row.');
  const columns = table.columns.length;
  const cells = line.cells.slice(0, columns).map(({ node }) => node);
  if (col >= cells.length && col < columns)
    cells.push(...(yield* completed(line, row, tableGrid(table).positions[row] ?? [])));
  const cell = cells[col];
  if (cell === undefined) throw new NotEditable('This table has no such column.');
  yield* plan(cell);
}
