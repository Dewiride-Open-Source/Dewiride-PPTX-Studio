/**
 * A table's paint, in its own space: its background, its cells' fills, its borders and its diagonals.
 *
 * Which line runs where is `borders.ts`'s and how one is drawn `stroke.ts`'s; the order they are painted
 * in is C11's (`corpus/ground-truth/table-borders/order.json`; ADR 0070).
 */

import {
  tableBackground,
  tableCellFill,
  themedEffects,
  themedFill,
  type TableSourced,
  type Themeable,
} from '@pptx-studio/model';
import type { Fill } from '@pptx-studio/paint';

import { withEffects, withInnerShadows } from '../effects/filter.js';
import type { Placed } from '../layout.js';
import { element, type SvgElement } from '../node.js';
import { fillAttributes, type Defs } from '../paint.js';
import type { Box } from '../transform.js';

import { tableBorders, tableDiagonals } from './borders.js';
import { canvasOf, contextOf, type Canvas } from './canvas.js';
import type { PlacedTable } from './layout.js';
import { fillEdge } from './pixels.js';
import { borderNodes, diagonalNodes, isPlain } from './stroke.js';

/** A fill over a box, on whole pixels: neighbours share an edge and leave no seam between them. */
function fillNodes(
  stated: TableSourced<Themeable<Fill>> | null,
  box: Box,
  canvas: Canvas,
): readonly SvgElement[] {
  if (stated === null) return [];
  const { fill, phClr } = themedFill(stated.value, canvas.theme, canvas.colors);
  const { placed, defs, grid } = canvas;
  const attrs = fillAttributes(fill, contextOf(canvas, phClr), box, placed.frame, defs);
  if (attrs['fill'] === 'none') return [];
  const [left, right] = [fillEdge(grid, 'x', box.x), fillEdge(grid, 'x', box.x + box.cx)];
  const [top, bottom] = [fillEdge(grid, 'y', box.y), fillEdge(grid, 'y', box.y + box.cy)];
  const place = { x: left, y: top, width: right - left, height: bottom - top };
  const crisp = { 'shape-rendering': 'crispEdges', ...defs.ofDevice };
  return [element('rect', { ...place, ...attrs, ...crisp })];
}

/**
 * Everything of a table but its text, in the order it is painted: a border with a gradient or a
 * pattern comes after the diagonals, and the table's effects are of all of it.
 */
export function tableNodes(placed: Placed, layout: PlacedTable, defs: Defs): readonly SvgElement[] {
  const { table, style, grid, cells } = layout;
  const canvas = canvasOf(placed, defs);
  const whole: Box = { x: 0, y: 0, cx: placed.frame.cx, cy: placed.frame.cy };
  const under = tableBackground(table, style);
  const borders = tableBorders(layout, canvas);
  const nodes = [
    ...fillNodes(under.fill, whole, canvas),
    ...cells.flatMap(({ row, col, box }) =>
      fillNodes(tableCellFill(table, style, grid, row, col), box, canvas),
    ),
    ...borders.filter(isPlain).flatMap((run) => borderNodes(run, canvas)),
    ...tableDiagonals(layout, canvas).flatMap((run) => diagonalNodes(run, canvas)),
    ...borders.filter((run) => !isPlain(run)).flatMap((run) => borderNodes(run, canvas)),
  ];
  if (under.effects === null) return nodes;
  const { effects, phClr } = themedEffects(under.effects.value, canvas.theme, canvas.colors);
  const ctx = contextOf(canvas, phClr);
  // A table is one picture to an effect: its inner shadows lie over its borders (C16, `inner`).
  return withEffects(withInnerShadows(nodes, effects, ctx, defs), effects, ctx, whole, defs);
}
