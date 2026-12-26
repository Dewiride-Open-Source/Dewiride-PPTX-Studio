/**
 * Experiment C14, step 4 - what PowerPoint makes of the editor's own version of every edit.
 *
 * ```
 * node tools/ground-truth/model/tables/edits/verify-edits.ts <dir>
 * powershell -File tools/ground-truth/model/tables/edits/author.ps1 -Dir <dir> -Deck ours -NoEdit
 * node tools/ground-truth/model/tables/edits/verify-edits.ts <dir> --saved
 * ```
 *
 * The first writes `ours.pptx` with this tree's built packages; the last throws unless PowerPoint
 * opened it and saved each table holding what it holds after PowerPoint's own edit.
 */

import { readFileSync, writeFileSync } from 'node:fs';
import { registerHooks } from 'node:module';
import { join } from 'node:path';
import { pathToFileURL } from 'node:url';

import { repoPath } from '../../../../repo/root.ts';
import { entry, readZip } from '../../../lib/zip.ts';
import { cellsOf, holdingOf, spansOf } from './models.ts';
import { deckOf, frameXml, PROBES } from './probes.ts';

const [dir, step] = process.argv.slice(2);
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/model/tables/edits/verify-edits.ts <dir> [--saved]');
}

const frameIn = (slide: string): string =>
  /<p:graphicFrame>[\s\S]*<\/p:graphicFrame>/.exec(slide)?.[0] ?? '';

/** What every cell of each slide's table holds, in one deck. */
function holdingsIn(name: string): readonly string[] {
  const zip = readZip(new Uint8Array(readFileSync(join(dir ?? '', `${name}.pptx`))));
  return PROBES.map((_, index) => {
    const slide = entry(zip, `ppt/slides/slide${String(index + 1)}.xml`);
    const cells = cellsOf(frameIn(new TextDecoder().decode(slide)));
    return JSON.stringify(cells.map((row) => row.map((cell) => [spansOf(cell), holdingOf(cell)])));
  });
}

if (step === '--saved') {
  const [ours, theirs] = [holdingsIn('ours-before'), holdingsIn('edits-after')];
  const differing = PROBES.filter((_, index) => ours[index] !== theirs[index]).map(({ id }) => id);
  if (differing.length > 0) throw new Error(`PowerPoint saved otherwise: ${differing.join(', ')}`);
  console.log(`${String(PROBES.length)}/${String(PROBES.length)} tables saved alike`);
} else {
  // The editor names the packages as the site does, which installs them.
  registerHooks({
    resolve(specifier, context, next) {
      const name = /^@pptx-studio\/(.+)$/.exec(specifier)?.[1];
      const built = name && pathToFileURL(repoPath(`packages/${name}/dist/index.js`)).href;
      return next(built ?? specifier, context);
    },
  });
  const { editOf } = await import('./ours.ts');
  const edited = PROBES.map((probe) =>
    frameIn(editOf(frameXml(probe), probe.at, probe.edit).slide),
  );
  writeFileSync(join(dir, 'ours.pptx'), deckOf(edited));
  console.log(`${String(edited.length)} edits written`);
}
