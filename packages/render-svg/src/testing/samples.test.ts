/**
 * Whether the figures PowerPoint's samples are read off are where a browser draws them; ADR 0071.
 */

import { describe, expect, it } from 'vitest';

import curved from '../../../../corpus/ground-truth/line-ends/curved.json' with { type: 'json' };
import inset from '../../../../corpus/ground-truth/line-ends/inset.json' with { type: 'json' };
import ordinary from '../../../../corpus/ground-truth/line-ends/pixels.json' with { type: 'json' };
import thin from '../../../../corpus/ground-truth/line-ends/thin.json' with { type: 'json' };
import { renderSlide, slideNode } from '../slide.js';

import { furthest, greysOf, rasterOf, type PixelBox } from './raster.js';
import { AS_WRITTEN, layersOf, sampled } from './samples.js';
import { slideOf } from './sheet.js';

const SLIDE = { cx: 12192000, cy: 6858000 };
const SIZE = { idPrefix: 's', width: 960, height: 540 };

/**
 * How many times as large a picture is drawn, so that a browser's own antialiasing is that much
 * finer.
 */
const CLOSE_UP = 16;
/** Enough samples of a pixel that size to be its area. */
const BY_AREA = { across: 8, down: 4, inset: 0.5 };
/** Half of the sixteenth of a pixel PowerPoint keeps a corner to, in greys. */
const WITHIN = 255 / 32;

/** A picture `across` pixels wide, as many times smaller again. */
function shrunk(greys: readonly number[], across: number): readonly number[] {
  const width = across / CLOSE_UP;
  const means = new Array<number>(greys.length / CLOSE_UP ** 2).fill(0);
  greys.forEach((grey, i) => {
    const row = Math.floor(i / across / CLOSE_UP);
    const at = row * width + Math.floor((i % across) / CLOSE_UP);
    means[at] = (means[at] ?? NaN) + grey / CLOSE_UP ** 2;
  });
  return means;
}

const PICTURES = [
  ...[...ordinary.pictures, ...thin.pictures],
  ...[...inset.pictures, ...curved.pictures],
];

describe('layersOf', () => {
  it.each(PICTURES)(
    'has every figure of "$id" where a browser draws it',
    async ({ xml, left, top, greys }) => {
      const [across, down] = [((greys[0] ?? '').length / 2) * CLOSE_UP, greys.length * CLOSE_UP];
      const [x, y] = [left * CLOSE_UP, top * CLOSE_UP];

      const box: PixelBox = [left, top, left + across / CLOSE_UP, top + down / CLOSE_UP];
      const picture = await rasterOf(renderSlide(slideOf(xml), SLIDE, SIZE), across, down, box);
      const seen = shrunk(greysOf(picture, [0, 0, across, down]), across);

      const { node } = slideNode(slideOf(xml), SLIDE, SIZE);
      const layers = layersOf(node, SIZE.width * CLOSE_UP, AS_WRITTEN);
      const read = shrunk(sampled(layers, [x, y, x + across, y + down], BY_AREA), across);

      expect(Math.min(...seen)).toBeLessThan(255);
      expect(furthest(read, seen)).toBeLessThan(WITHIN);
    },
  );
});
