/** The text of placed shapes, as the blocks a text layer is mounted from. */

import { flatten, textBlocksOf, type Placed, type TextEngine } from '@pptx-studio/render-svg';

import type { LayerBlock } from './layer.js';

const EMU_PER_POINT = 12700;

/**
 * Every block of text on a slide, in the order it is read: the shapes' own, and a table's row by
 * row from its first column, which is not the order its cells are painted in.
 */
export function layerBlocksOf(
  placed: readonly Placed[],
  engine: TextEngine,
): readonly LayerBlock[] {
  return flatten(placed).flatMap((one): LayerBlock[] =>
    textBlocksOf(one, engine)
      .map(({ block, box, cell }) => ({
        block,
        leftPt: box.x / EMU_PER_POINT,
        topPt: box.y / EMU_PER_POINT,
        widthPt: box.cx / EMU_PER_POINT,
        heightPt: box.cy / EMU_PER_POINT,
        cNvPrId: one.shape.cNvPrId,
        name: one.shape.name,
        cell: cell === null ? null : { row: cell.row, col: cell.col },
      }))
      .toSorted((a, b) =>
        a.cell === null || b.cell === null ? 0 : a.cell.row - b.cell.row || a.cell.col - b.cell.col,
      ),
  );
}
