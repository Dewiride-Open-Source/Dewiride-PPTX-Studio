/**
 * Experiment C14, step 1 - one package, one table per slide, and the edits PowerPoint is to make.
 *
 * ```
 * node tools/ground-truth/model/tables/edits/build-deck.ts <out-dir>
 * ```
 */

import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { deckOf, frameXml, PROBES } from './probes.ts';

const dir = process.argv[2];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/model/tables/edits/build-deck.ts <out-dir>');
}
mkdirSync(dir, { recursive: true });

writeFileSync(join(dir, 'edits.pptx'), deckOf(PROBES.map(frameXml)));
writeFileSync(
  join(dir, 'edits-inputs.json'),
  JSON.stringify(
    PROBES.map(({ id, at: [row, col], edit }) => ({ id, row, col, ...edit })),
    null,
    2,
  ),
);
console.log(`${String(PROBES.length)} probes`);
