/** The edits of experiment C14 as the site's editor makes them. */

import { parseSheet, tableGrid } from '@pptx-studio/model';
import {
  applyEdits,
  descendantElements,
  outOfOrderChildren,
  parseXmlString,
  serializeXmlString,
} from '@pptx-studio/xml';

import { planInCell } from '../../../../../website/src/demos/editor/edits/cell.ts';
import {
  planRecolour,
  planRecolourText,
} from '../../../../../website/src/demos/editor/edits/paint.ts';
import { applyAll } from '../../../../../website/src/demos/editor/edits/plan.ts';
import { paragraphsOf, planRetext } from '../../../../../website/src/demos/editor/edits/text.ts';
import type { Edit, Typing } from './probes.ts';

const PART = '/ppt/slides/slide1.xml';

export const slideOf = (frame: string): string =>
  '<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
  'xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:spTree>' +
  '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' +
  `${frame}</p:spTree></p:cSld></p:sld>`;

const paragraphsIn = (text: string): string[][] =>
  text.split('\n').map((paragraph) => paragraph.split('\v'));

/** What some typing leaves of a text, and what of it is after the caret. */
function typedText(was: string, { from, to, text }: Typing): readonly string[][][] {
  const after = was.slice(to ?? was.length);
  return [was.slice(0, from) + text + after, after].map(paragraphsIn);
}

/** The slide of a table's frame. */
export interface Edited {
  /** The position that took the edit, which for a merged cell is the first it covers. */
  readonly at: readonly [row: number, col: number];
  readonly slide: string;
  /** The children the schema puts elsewhere than they are. */
  readonly misplaced: readonly string[];
  /** The slide once the edit is undone. */
  readonly undone: string;
}

export function editOf(xml: string, [row, col]: readonly [number, number], edit: Edit): Edited {
  const document = parseXmlString(slideOf(xml));
  const [shape] = parseSheet(document.root, PART).shapes;
  const place = shape?.table && tableGrid(shape.table).positions[row]?.[col];
  if (shape === undefined || place === undefined) throw new Error('a probe holds one table');
  const was = paragraphsOf(place.cell?.text)
    .map((segments) => segments.join('\v'))
    .join('\n');
  const inverses = applyAll(
    planInCell(shape, place, (cell) => {
      if (edit.kind === 'type') {
        const [wanted = [], after] = typedText(was, edit);
        return planRetext(cell, wanted, after);
      }
      return edit.kind === 'fill' ? planRecolour(cell, edit.hex) : planRecolourText(cell, edit.hex);
    }),
  );
  const slide = serializeXmlString(document);
  const misplaced = [...descendantElements(document.root)].flatMap((one) =>
    outOfOrderChildren(one).map(({ detail }) => detail),
  );
  parseSheet(parseXmlString(slide).root, PART);
  applyEdits(inverses);
  return { at: [place.row, place.col], slide, misplaced, undone: serializeXmlString(document) };
}
