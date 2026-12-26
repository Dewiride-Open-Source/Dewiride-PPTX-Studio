/**
 * Experiment C15, step 1 - the probes, fifteen pictures to a slide, in one package.
 *
 * ```
 * node tools/ground-truth/paint/picture-borders/build-deck.ts <out-dir>
 * ```
 */

import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { writeBmp } from '../../lib/bmp.ts';
import { buildSheetPackage, IDENTITY_CLR_MAP, SCHEME_ONE } from '../../lib/sheet-pptx.ts';
import { IMAGE_REL, pictureXml, PROBES, slidesOf } from './probes.ts';

const dir = process.argv[2];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/paint/picture-borders/build-deck.ts <out-dir>');
}
mkdirSync(dir, { recursive: true });

const BACKGROUND =
  '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>';
const RELATIONSHIPS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const RELS = [
  {
    id: 'rId1',
    type: `${RELATIONSHIPS}/slideLayout`,
    target: '../slideLayouts/slideLayout1.xml',
  },
  { id: IMAGE_REL, type: `${RELATIONSHIPS}/image`, target: '../media/white.bmp' },
];
const slides = slidesOf(PROBES);

writeFileSync(
  join(dir, 'picture-borders.pptx'),
  buildSheetPackage({
    themes: [{ scheme: SCHEME_ONE, rgbDarkLight: true, majorLatin: 'Arial', minorLatin: 'Arial' }],
    masters: [{ theme: 0, clrMap: IDENTITY_CLR_MAP, bg: BACKGROUND }],
    layouts: [{ master: 0, type: 'blank', name: 'Blank' }],
    slides: slides.map((slide) => ({
      layout: 0,
      shapes: slide.map(({ probe, at, color }, i) => pictureXml(probe, i + 2, at, color)),
      rels: RELS,
    })),
    media: [{ name: 'white.bmp', bytes: writeBmp(4, 4, () => 0xffffff, 96) }],
  }),
);
console.log(`${String(PROBES.length)} probes on ${String(slides.length)} slides`);
