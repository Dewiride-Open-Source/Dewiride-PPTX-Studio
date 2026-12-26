/** The fill of a shape or a table's cell, and the colour of its text, as PowerPoint writes them. */

import {
  childElements,
  insertInOrder,
  newAttribute,
  newElement,
  type XElement,
  type XmlEdit,
} from '@pptx-studio/xml';

import {
  NS_A,
  NS_P,
  child,
  contentElements,
  fillElement,
  is,
  paragraphElements,
  shapeProperties,
} from './locate.ts';
import { NotEditable, cloneOf, drawingPrefix, qn, type Plan } from './plan.ts';
import { bodyOf } from './text.ts';

/** A six-digit hex value in the form `a:srgbClr` takes, or a refusal. */
function hexValue(hex: string): string {
  const value = hex.replace('#', '').toUpperCase();
  if (!/^[0-9A-F]{6}$/.test(value)) throw new NotEditable(`${hex} is not a six-digit hex colour.`);
  return value;
}

/** A solid fill, as transparent as the colour it replaces. */
function solidFill(a: string, value: string, was?: XElement): XElement {
  const color = was === undefined ? undefined : childElements(was)[0];
  const alpha = color === undefined ? undefined : child(color, NS_A, 'alpha');
  const rgb = newElement(
    qn(a, 'srgbClr'),
    [newAttribute('val', value)],
    alpha === undefined ? [] : [cloneOf(alpha)],
  );
  return newElement(qn(a, 'solidFill'), [], [rgb]);
}

function replaceFill(a: string, parent: XElement, value: string): readonly XmlEdit[] {
  const existing = fillElement(parent);
  const color =
    existing !== undefined && is(existing, NS_A, 'solidFill')
      ? childElements(existing)[0]
      : undefined;
  const plain =
    color !== undefined &&
    is(color, NS_A, 'srgbClr') &&
    childElements(color).every((one) => is(one, NS_A, 'alpha'));
  if (plain) return [{ kind: 'setAttribute', element: color, qname: 'val', value }];
  // Planned before the removal: its index is read from the tree as it stands, and the removal is
  // addressed by node.
  const insert = insertInOrder(parent, solidFill(a, value, existing));
  return existing === undefined
    ? [insert]
    : [insert, { kind: 'removeChild', parent, node: existing }];
}

/** An element's DrawingML child, written where the schema puts it when there is none. */
function* childOf(parent: XElement, local: string): Plan<XElement> {
  const there = child(parent, NS_A, local);
  if (there !== undefined) return there;
  const node = newElement(qn(drawingPrefix(parent), local));
  yield [insertInOrder(parent, node)];
  return node;
}

/**
 * The element that holds a fill: a cell's `a:tcPr`, a connector's `a:ln`, or a shape's `p:spPr`.
 */
function* paintedPart(holder: XElement): Plan<XElement> {
  if (is(holder, NS_A, 'tc')) return yield* childOf(holder, 'tcPr');
  if (is(holder, NS_P, 'pic'))
    throw new NotEditable('A picture keeps its image; it has no fill to colour.');
  if (is(holder, NS_P, 'grpSp')) {
    throw new NotEditable('A group has no colour of its own; colour the shapes inside it.');
  }
  const properties = shapeProperties(holder);
  if (properties === undefined) {
    throw new NotEditable('A chart or a diagram is preserved as it is; colour a cell of a table.');
  }
  return is(holder, NS_P, 'cxnSp') ? yield* childOf(properties, 'ln') : properties;
}

/**
 * Paint a shape or a cell one colour: an `a:solidFill` in place of whichever fill it declared. A
 * connector's colour is its line's.
 */
export function* planRecolour(holder: XElement, hex: string): Plan {
  const value = hexValue(hex);
  const parent = yield* paintedPart(holder);
  yield replaceFill(drawingPrefix(parent), parent, value);
}

/**
 * Colour every character of a text, its paragraphs' marks among them, as PowerPoint does with a font
 * colour over the whole text (ADR 0055, C14).
 */
export function* planRecolourText(holder: XElement, hex: string): Plan {
  const value = hexValue(hex);
  const body = yield* bodyOf(holder);
  const paragraphs = paragraphElements(body);
  const [first] = paragraphs;
  if (first === undefined) throw new NotEditable('This text body has no paragraph to colour.');
  const a = drawingPrefix(first);

  const missing: XmlEdit[] = [];
  for (const [at, paragraph] of paragraphs.entries()) {
    const content = contentElements(paragraph);
    for (const one of content) {
      if (child(one, NS_A, 'rPr') === undefined)
        missing.push(insertInOrder(one, newElement(qn(a, 'rPr'))));
    }
    // A mark that says nothing has the colour of the one before it, which only the first is without.
    if (at === 0 && content.length === 0 && child(paragraph, NS_A, 'endParaRPr') === undefined)
      missing.push(insertInOrder(paragraph, newElement(qn(a, 'endParaRPr'))));
  }
  yield missing;

  const fills: XmlEdit[] = [];
  for (const paragraph of paragraphs) {
    for (const one of contentElements(paragraph)) {
      const rPr = child(one, NS_A, 'rPr');
      if (rPr !== undefined) fills.push(...replaceFill(a, rPr, value));
    }
    const end = child(paragraph, NS_A, 'endParaRPr');
    if (end !== undefined) fills.push(...replaceFill(a, end, value));
  }
  yield fills;
}
