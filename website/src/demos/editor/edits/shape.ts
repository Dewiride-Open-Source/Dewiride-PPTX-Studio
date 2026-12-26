/** Moving and deleting a shape, as PowerPoint writes them (ADR 0055). */

import { insertInOrder, newAttribute, newElement, type XElement } from '@pptx-studio/xml';
import type { Frame } from '@pptx-studio/render-svg';

import { NS_A, attributeOf, child, shapeProperties, transformElement } from './locate.ts';
import { NotEditable, drawingPrefix, qn, type Plan } from './plan.ts';

const emu = (value: number): string => String(Math.round(value));

function newTransform(a: string, frame: Frame, dx: number, dy: number): XElement {
  const attributes = [];
  if (frame.rot !== 0) attributes.push(newAttribute('rot', String(Math.round(frame.rot * 60000))));
  if (frame.flipH) attributes.push(newAttribute('flipH', '1'));
  if (frame.flipV) attributes.push(newAttribute('flipV', '1'));
  return newElement(qn(a, 'xfrm'), attributes, [
    newElement(qn(a, 'off'), [
      newAttribute('x', emu(frame.x + dx)),
      newAttribute('y', emu(frame.y + dy)),
    ]),
    newElement(qn(a, 'ext'), [
      newAttribute('cx', emu(frame.cx)),
      newAttribute('cy', emu(frame.cy)),
    ]),
  ]);
}

/**
 * Move by a step in the units the shape's own position is in. A shape that inherits its transform is
 * given one at the frame it resolved to, which is what PowerPoint writes when a placeholder is dragged.
 */
export function* planMove(shape: XElement, frame: Frame, dx: number, dy: number): Plan {
  const xfrm = transformElement(shape);
  if (xfrm === undefined) {
    const properties = shapeProperties(shape);
    if (properties === undefined)
      throw new NotEditable('This frame declares no transform to move.');
    yield [insertInOrder(properties, newTransform(drawingPrefix(properties), frame, dx, dy))];
    return;
  }
  const off = child(xfrm, NS_A, 'off');
  if (off === undefined) {
    const a = drawingPrefix(xfrm);
    yield [
      insertInOrder(
        xfrm,
        newElement(qn(a, 'off'), [
          newAttribute('x', emu(frame.x + dx)),
          newAttribute('y', emu(frame.y + dy)),
        ]),
      ),
    ];
    return;
  }
  const x = Number(attributeOf(off, 'x') ?? '0');
  const y = Number(attributeOf(off, 'y') ?? '0');
  yield [
    { kind: 'setAttribute', element: off, qname: 'x', value: emu(x + dx) },
    { kind: 'setAttribute', element: off, qname: 'y', value: emu(y + dy) },
  ];
}

/** Take the shape out of its tree; the inverse puts it back at the same index. */
export function* planDelete(shape: XElement): Plan {
  const parent = shape.parent;
  if (parent === undefined) throw new NotEditable('This shape has no parent to be removed from.');
  yield [{ kind: 'removeChild', parent, node: shape }];
}
