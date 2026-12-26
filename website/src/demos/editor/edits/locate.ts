/**
 * Finding the pieces of a shape, or of a table's cell, that the editor writes to.
 *
 * Everything is matched by namespace URI and local name, never by the prefix in
 * the file: `p:` and `a:` are conventions PowerPoint happens to use and a
 * conforming writer may spell them anything.
 */

import {
  childElements,
  descendantElements,
  namespaceOf,
  textContent,
  type XElement,
} from '@pptx-studio/xml';

export const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
export const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

export function is(element: XElement, uri: string, local: string): boolean {
  return element.local === local && namespaceOf(element) === uri;
}

export function child(parent: XElement, uri: string, local: string): XElement | undefined {
  return childElements(parent).find((one) => is(one, uri, local));
}

export function attributeOf(element: XElement, qname: string): string | undefined {
  return element.attributes.find((attr) => attr.qname === qname)?.value;
}

/** `p:spPr` or `p:grpSpPr`, where geometry and paint live. A graphic frame has neither. */
export function shapeProperties(shape: XElement): XElement | undefined {
  return child(shape, NS_P, 'spPr') ?? child(shape, NS_P, 'grpSpPr');
}

/** The `a:xfrm` a shape declares, or a graphic frame's own `p:xfrm`. */
export function transformElement(shape: XElement): XElement | undefined {
  const properties = shapeProperties(shape);
  return properties === undefined ? child(shape, NS_P, 'xfrm') : child(properties, NS_A, 'xfrm');
}

const FILL_KINDS: ReadonlySet<string> = new Set([
  'noFill',
  'solidFill',
  'gradFill',
  'blipFill',
  'pattFill',
  'grpFill',
]);

/** The fill an element declares, whichever kind, or undefined when it inherits one. */
export function fillElement(parent: XElement): XElement | undefined {
  return childElements(parent).find(
    (one) => namespaceOf(one) === NS_A && FILL_KINDS.has(one.local),
  );
}

const GRAPHIC_KINDS: Readonly<Record<string, string>> = {
  'http://schemas.openxmlformats.org/drawingml/2006/chart': 'chart',
  'http://schemas.openxmlformats.org/drawingml/2006/table': 'table',
  'http://schemas.openxmlformats.org/drawingml/2006/diagram': 'SmartArt',
  'http://schemas.openxmlformats.org/presentationml/2006/ole': 'OLE object',
};

/** What a graphic frame holds, from its `a:graphicData/@uri`. */
export function graphicKind(frame: XElement): string {
  for (const element of descendantElements(frame)) {
    if (!is(element, NS_A, 'graphicData')) continue;
    const uri = attributeOf(element, 'uri');
    return uri === undefined ? 'graphic' : (GRAPHIC_KINDS[uri] ?? 'graphic');
  }
  return 'graphic';
}

/** A shape's `p:txBody`, or a cell's `a:txBody`. */
export function textBody(holder: XElement): XElement | undefined {
  return child(holder, NS_P, 'txBody') ?? child(holder, NS_A, 'txBody');
}

export function paragraphElements(body: XElement): XElement[] {
  return childElements(body).filter((one) => is(one, NS_A, 'p'));
}

/** The text of a run or a field, or nothing where it holds none. */
export function textIn(holder: XElement): string {
  const t = child(holder, NS_A, 't');
  return t === undefined ? '' : textContent(t);
}

/**
 * The runs, breaks and fields of a paragraph in order, less a run of no text, which PowerPoint takes
 * for nothing at all (C14, `textless`).
 */
export function contentElements(paragraph: XElement): XElement[] {
  return childElements(paragraph).filter(
    (one) =>
      is(one, NS_A, 'br') || is(one, NS_A, 'fld') || (is(one, NS_A, 'r') && textIn(one) !== ''),
  );
}
