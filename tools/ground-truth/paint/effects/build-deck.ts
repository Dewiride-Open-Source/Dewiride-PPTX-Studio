/**
 * Experiment C16, step 1 - the probes, nine to a slide, in one package.
 *
 * ```
 * node tools/ground-truth/paint/effects/build-deck.ts <out-dir>
 * ```
 */

import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { writeBmp } from '../../lib/bmp.ts';
import { buildSheetPackage, IDENTITY_CLR_MAP, SCHEME_ONE } from '../../lib/sheet-pptx.ts';
import { IMAGE_RELS, PROBES, probeXml, slidesOf } from './probes.ts';

const dir = process.argv[2];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/paint/effects/build-deck.ts <out-dir>');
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
  ...Object.entries(IMAGE_RELS).map(([name, id]) => ({
    id,
    type: `${RELATIONSHIPS}/image`,
    target: `../media/${name}.bmp`,
  })),
];
const slides = slidesOf(PROBES);

writeFileSync(
  join(dir, 'effects.pptx'),
  buildSheetPackage({
    themes: [{ scheme: SCHEME_ONE, rgbDarkLight: true, majorLatin: 'Arial', minorLatin: 'Arial' }],
    masters: [{ theme: 0, clrMap: IDENTITY_CLR_MAP, bg: BACKGROUND }],
    layouts: [{ master: 0, type: 'blank', name: 'Blank' }],
    slides: slides.map((slide) => ({
      layout: 0,
      shapes: slide.map(({ probe, at }, i) => probeXml(probe, i + 2, at)),
      rels: RELS,
    })),
    media: [
      { name: 'black.bmp', bytes: writeBmp(4, 4, () => 0, 96) },
      { name: 'half.bmp', bytes: writeBmp(80, 60, (x) => (x < 40 ? 0xff0000 : 0), 96) },
    ],
  }),
);
console.log(`${String(PROBES.length)} probes on ${String(slides.length)} slides`);
