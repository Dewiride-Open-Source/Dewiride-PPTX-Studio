/** A gesture as batches of XML edits, and the new markup one writes. */

import {
  applyEdits,
  insertInOrder,
  prefixFor,
  type XElement,
  type XNode,
  type XmlEdit,
} from '@pptx-studio/xml';

import { NS_A } from './locate.ts';

/** A gesture this shape cannot take, in words a visitor can act on. */
export class NotEditable extends Error {}

/** Batches of edits; each batch is applied before the next is planned. */
export type Plan<Found = void> = Generator<readonly XmlEdit[], Found, undefined>;

export const qn = (prefix: string, local: string): string =>
  prefix === '' ? local : `${prefix}:${local}`;

export function drawingPrefix(near: XElement): string {
  const prefix = prefixFor(near, NS_A);
  if (prefix === undefined) {
    throw new NotEditable(
      'This slide binds no prefix for DrawingML, so nothing can be added to it.',
    );
  }
  return prefix;
}

/** A copy for the same part, whose text is the original's own wherever that has not been edited. */
export function cloneOf(element: XElement): XElement {
  const attributes = element.attributes.map((attr) => ({ ...attr }));
  const copy: XElement = { ...element, parent: undefined, attributes, children: [] };
  copy.children = element.children.map((one) => {
    const child: XNode = one.type === 'element' ? cloneOf(one) : { ...one };
    child.parent = copy;
    return child;
  });
  return copy;
}

/** Siblings inserted in order, at the position the schema gives the first of them. */
export function appended(parent: XElement, nodes: readonly XElement[]): XmlEdit[] {
  const [head, ...rest] = nodes;
  if (head === undefined) return [];
  const first = insertInOrder(parent, head);
  return [
    first,
    ...rest.map((node, i) => ({
      kind: 'insertChild' as const,
      parent,
      index: first.index + i + 1,
      node,
    })),
  ];
}

/**
 * Apply a plan batch by batch and return the inverses in the order that undoes
 * it. A refused batch rolls the earlier ones back before rethrowing, so a
 * refused gesture leaves the tree as it found it.
 */
export function applyAll(plan: Plan): XmlEdit[] {
  const inverses: XmlEdit[] = [];
  try {
    for (const batch of plan) {
      if (batch.length > 0) inverses.unshift(...applyEdits(batch));
    }
  } catch (cause) {
    applyEdits(inverses);
    throw cause;
  }
  return inverses;
}
