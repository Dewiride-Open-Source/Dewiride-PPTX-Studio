/** The one reader of an `xsd:boolean`: four spellings, the only ones PowerPoint opens a file with. */

import { attributeValue } from '@pptx-studio/xml';
import type { XElement } from '@pptx-studio/xml';

import { ModelError } from '../errors.js';

/** What a flag says, or `undefined` where the element does not carry it. */
export function flagOf(element: XElement, name: string, partName: string): boolean | undefined {
  const raw = attributeValue(element, name);
  if (raw === undefined) return undefined;
  if (raw === '1' || raw === 'true') return true;
  if (raw === '0' || raw === 'false') return false;
  throw new ModelError(
    'MODEL_FLAG',
    `${element.qname}/@${name} is "${raw}", which is not 1, true, 0 or false`,
    partName,
    name,
  );
}
