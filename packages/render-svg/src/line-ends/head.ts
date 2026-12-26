/** A line's head as a node in the line's own space, so that a gradient runs through both as one. */

import type { HeadCorner } from '@pptx-studio/paint';

import { element, num, type SvgElement } from '../node.js';
import { asFill, type Attrs } from '../paint.js';
import type { Vec } from '../transform.js';

import type { PlacedHead } from './fit.js';

/** Past the sharpest corner an open arrow has, 3.74 pens, so that every one comes to a point. */
const POINTED = 8;

/** Where the points of a head are drawn. */
export interface HeadPlaces {
  /** The corners of a filled one. */
  readonly bent: (point: Vec) => Vec;
  /** The line an open one is stroked along, and the ends of an oval. */
  readonly middle: (point: Vec) => Vec;
}

const AS_WRITTEN: HeadPlaces = { bent: (point) => point, middle: (point) => point };

/**
 * One head, inked as `pen` strokes its line: filled, or an open arrow stroked with that pen itself.
 */
export function headNode(
  { head, at, back }: PlacedHead,
  pen: Readonly<Attrs>,
  { bent, middle }: HeadPlaces = AS_WRITTEN,
): SvgElement {
  const { figure } = head;
  const by =
    (place: (point: Vec) => Vec) =>
    ([along, side]: HeadCorner): string => {
      const { x, y } = place({
        x: at.x + back.x * along - back.y * side,
        y: at.y + back.y * along + back.x * side,
      });
      return `${num(x)} ${num(y)}`;
    };
  if (figure.kind === 'open') {
    return element('path', {
      'data-head': 'open',
      d: `M${figure.corners.map(by(middle)).join('L')}`,
      ...pen,
      fill: 'none',
      'stroke-linecap': 'round',
      'stroke-linejoin': 'miter',
      'stroke-miterlimit': POINTED,
      'stroke-dasharray': null,
    });
  }
  if (figure.kind === 'polygon') {
    const d = `M${figure.corners.map(by(bent)).join('L')}Z`;
    return element('path', { 'data-head': 'filled', d, ...asFill(pen) });
  }
  const { along, across } = figure;
  const turn = num((Math.atan2(back.y, back.x) * 180) / Math.PI);
  const half = (end: HeadCorner): string =>
    `A${num(along)} ${num(across)} ${turn} 0 1 ${by(middle)(end)}`;
  const d = `M${by(middle)([along, 0])}${half([-along, 0])}${half([along, 0])}Z`;
  return element('path', { 'data-head': 'filled', d, ...asFill(pen) });
}
