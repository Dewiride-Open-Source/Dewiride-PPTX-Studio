/** Every measured line, border and table drawn at two widths: what its nodes say of theirs (ADR 0071). */

import { describe, expect, it } from 'vitest';

import curved from '../../../corpus/ground-truth/line-ends/curved.json' with { type: 'json' };
import figures from '../../../corpus/ground-truth/line-ends/figures.json' with { type: 'json' };
import inset from '../../../corpus/ground-truth/line-ends/inset.json' with { type: 'json' };
import pixels from '../../../corpus/ground-truth/line-ends/pixels.json' with { type: 'json' };
import thin from '../../../corpus/ground-truth/line-ends/thin.json' with { type: 'json' };
import borders from '../../../corpus/ground-truth/picture-borders.json' with { type: 'json' };
import lines from '../../../corpus/ground-truth/table-borders/lines.json' with { type: 'json' };
import brush from '../../../corpus/ground-truth/table-pixels/brush.json' with { type: 'json' };
import kinds from '../../../corpus/ground-truth/table-pixels/kinds.json' with { type: 'json' };

import type { SvgElement } from './node.js';
import { slideNode } from './slide.js';
import { isElement } from './testing/figures.js';
import { slideOf } from './testing/sheet.js';

interface Drawing {
  readonly id: string;
  readonly xml: string;
}

const DRAWINGS: Readonly<Record<string, readonly Drawing[]>> = {
  'the figures of lines': figures.probes,
  'the pictures of lines': pixels.pictures,
  'thin lines': thin.pictures,
  'inset pens': inset.pictures,
  curves: curved.pictures,
  'picture borders': borders.probes,
  'table borders': lines.probes,
  'table pens': kinds.probes,
  'table diagonals': brush.probes,
};

/** Two widths no whole number apart. */
const WIDTHS = [960, 1366] as const;
const SLIDE = { cx: 12192000, cy: 6858000 };
const OUTLINE = ['d', 'x', 'y', 'width', 'height'] as const;

const everyIn = (node: SvgElement): readonly SvgElement[] => [
  node,
  ...node.children.filter(isElement).flatMap(everyIn),
];

/** The outlines of what is drawn that do say they are a picture's own, or of what does not. */
function outlinesAt(width: number, { xml }: Drawing, isOwn: boolean): string {
  const { node } = slideNode(slideOf(xml), SLIDE, { idPrefix: 'e', width });
  return everyIn(node)
    .filter(({ tag }) => tag === 'path' || tag === 'rect')
    .filter(({ attrs }) => ('data-device' in attrs || 'data-head' in attrs) === isOwn)
    .map(({ tag, attrs }) => [tag, ...OUTLINE.map((name) => attrs[name])].join(' '))
    .join('\n');
}

const isAnother = (drawing: Drawing, isOwn: boolean): boolean => {
  const [one, other] = WIDTHS.map((width) => outlinesAt(width, drawing, isOwn));
  return one !== other;
};

describe('an outline that is another at another width', () => {
  it.each(Object.entries(DRAWINGS))('says so in every drawing of %s', (_, drawings) => {
    expect(drawings.filter((one) => isAnother(one, false)).map(({ id }) => id)).toEqual([]);
    expect(drawings.filter((one) => isAnother(one, true))).not.toEqual([]);
  });
});
