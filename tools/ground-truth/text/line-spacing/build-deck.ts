/**
 * Experiment T15, step 1 - one deck per face, one spacing per slide.
 *
 * ```
 * node tools/ground-truth/text/line-spacing/build-deck.ts <out-dir>
 * ```
 */

import { mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { buildSheetPackage, IDENTITY_CLR_MAP, SCHEME_ONE } from '../../lib/sheet-pptx.ts';
import {
  BODIES,
  bodyShape,
  FACES,
  OUTER,
  outerShape,
  OWN_RULES,
  PROBES,
  SHAPED,
  slideShapes,
  STACKS,
  stackShape,
} from './probes.ts';

const dir = process.argv[2];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/text/line-spacing/build-deck.ts <out-dir>');
}
mkdirSync(dir, { recursive: true });

const of = (face: string): readonly (readonly string[])[] =>
  PROBES.filter((probe) => probe.face === face).map(slideShapes);
const decks = [
  { id: 'control', slides: of('Courier New') },
  ...FACES.map((face) => ({ id: face.toLowerCase().replaceAll(' ', '-'), slides: of(face) })),
  { id: 'outer', slides: OUTER.map((probe) => [outerShape(probe)]) },
  { id: 'stacks', slides: STACKS.map((probe) => [stackShape(probe)]) },
  { id: 'rules', slides: OWN_RULES.map((probe) => [bodyShape(probe)]) },
  { id: 'bodies', slides: BODIES.map((probe) => [bodyShape(probe)]) },
  { id: 'shaped', slides: SHAPED.map((probe) => [bodyShape(probe)]) },
];
for (const { id, slides } of decks) {
  writeFileSync(
    join(dir, `${id}.pptx`),
    buildSheetPackage({
      themes: [
        { scheme: SCHEME_ONE, rgbDarkLight: true, majorLatin: 'Arial', minorLatin: 'Arial' },
      ],
      masters: [{ theme: 0, clrMap: IDENTITY_CLR_MAP }],
      layouts: [{ master: 0, type: 'blank', name: 'Blank' }],
      slides: slides.map((shapes) => ({ layout: 0, shapes })),
    }),
  );
}
writeFileSync(
  join(dir, 'spacing-inputs.json'),
  JSON.stringify({ decks: decks.map(({ id }) => ({ id })) }, null, 2),
);
const probes = [PROBES, OUTER, STACKS, BODIES, SHAPED].reduce((sum, { length }) => sum + length, 0);
console.log(`${String(probes)} probes in ${String(decks.length)} decks`);
