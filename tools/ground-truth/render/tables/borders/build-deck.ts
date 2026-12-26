/**
 * Experiment C11, step 1 - one package per question, one table per slide.
 *
 * ```
 * node tools/ground-truth/render/tables/borders/build-deck.ts <out-dir>
 * ```
 *
 * Writes `borders-inputs.json` for `read.ps1`. Throws where no probe tells a rule from a rival, so
 * PowerPoint is never asked a question its answer cannot settle.
 */

import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { buildSheetPackage, IDENTITY_CLR_MAP, SCHEME_ONE } from '../../../lib/sheet-pptx.ts';
import { agrees, predict, RIVALS, WINNERS } from './models.ts';
import { frameXml, PROBES, type Probe, type Question } from './probes.ts';

const dir = process.argv[2];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/render/tables/borders/build-deck.ts <out-dir>');
}
mkdirSync(dir, { recursive: true });

const BACKGROUND =
  '<p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>';

for (const [question, rivals] of Object.entries(RIVALS) as [Question, readonly string[]][]) {
  for (const rival of rivals) {
    const apart = PROBES.filter(
      (probe) =>
        probe.asks === question &&
        !agrees(predict(probe, WINNERS), predict(probe, { ...WINNERS, [question]: rival })),
    );
    if (apart.length === 0) throw new Error(`no ${question} probe tells ${rival} from the winner`);
  }
}

const decks = new Map<string, readonly Probe[]>([
  ['control', PROBES.filter((probe) => ['e-merged', 'r-same', 'o-all'].includes(probe.id))],
]);
for (const probe of PROBES) decks.set(probe.asks, [...(decks.get(probe.asks) ?? []), probe]);

for (const [id, probes] of decks) {
  writeFileSync(
    join(dir, `borders-${id}.pptx`),
    buildSheetPackage({
      themes: [
        { scheme: SCHEME_ONE, rgbDarkLight: true, majorLatin: 'Arial', minorLatin: 'Arial' },
      ],
      masters: [{ theme: 0, clrMap: IDENTITY_CLR_MAP, bg: BACKGROUND }],
      layouts: [{ master: 0, type: 'blank', name: 'Blank' }],
      slides: probes.map((probe) => ({ layout: 0, shapes: [frameXml(probe)] })),
    }),
  );
}
writeFileSync(
  join(dir, 'borders-inputs.json'),
  JSON.stringify(
    {
      decks: [...decks].map(([id, probes]) => ({
        id,
        file: `borders-${id}.pptx`,
        slides: probes.map((probe) => probe.id),
      })),
    },
    null,
    2,
  ),
);
console.log(`${String(PROBES.length)} probes in ${String(decks.size)} decks`);
