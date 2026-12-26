/**
 * Experiment C12, step 1 - one package per question, twelve tables to a slide.
 *
 * ```
 * node tools/ground-truth/render/tables/pixels/build-deck.ts <out-dir>
 * ```
 *
 * Writes `pixels-inputs.json` for `read.ps1`.
 */

import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { buildSheetPackage, IDENTITY_CLR_MAP, SCHEME_ONE } from '../../../lib/sheet-pptx.ts';
import { EXPORT_WIDTHS, PROBES, type Probe } from './probes.ts';

const dir = process.argv[2];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/render/tables/pixels/build-deck.ts <out-dir>');
}
mkdirSync(dir, { recursive: true });

const BACKGROUND =
  '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>';

const decks = new Map<string, Probe[][]>();
for (const probe of PROBES) {
  const slides = decks.get(probe.asks) ?? [];
  decks.set(probe.asks, slides);
  (slides[probe.slide] ??= []).push(probe);
}

for (const [id, slides] of decks) {
  writeFileSync(
    join(dir, `pixels-${id}.pptx`),
    buildSheetPackage({
      themes: [
        { scheme: SCHEME_ONE, rgbDarkLight: true, majorLatin: 'Arial', minorLatin: 'Arial' },
      ],
      masters: [{ theme: 0, clrMap: IDENTITY_CLR_MAP, bg: BACKGROUND }],
      layouts: [{ master: 0, type: 'blank', name: 'Blank' }],
      slides: slides.map((probes) => ({
        layout: 0,
        shapes: probes.map((probe, i) => probe.xml(i + 2)),
      })),
    }),
  );
}
writeFileSync(
  join(dir, 'pixels-inputs.json'),
  JSON.stringify(
    {
      widths: EXPORT_WIDTHS,
      decks: [...decks.keys()].map((id) => ({ id, file: `pixels-${id}.pptx` })),
    },
    null,
    2,
  ),
);
console.log(`${String(PROBES.length)} probes in ${String(decks.size)} decks`);
