/**
 * Experiment C14, step 3 - score every rule against what PowerPoint saved.
 *
 * ```
 * node tools/ground-truth/model/tables/edits/analyse.ts <dir> [--fixture] [--show <probe>]
 * ```
 *
 * Throws unless an edit changed one cell and nothing else, both readings of the deck saved the same,
 * each rule's winner fits all of its probes and each rival misses one.
 */

import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { repoPath } from '../../../../repo/root.ts';
import { fixtureJson } from '../../../lib/json.ts';
import { entry, readZip } from '../../../lib/zip.ts';
import {
  aroundCells,
  cellsOf,
  fits,
  heldAt,
  holdingOf,
  predict,
  RIVALS,
  scoresOf,
  spansOf,
  WINNERS,
  type Edited,
  type Question,
} from './models.ts';
import { frameXml, PROBES, type Probe } from './probes.ts';

const FIXTURE = repoPath('corpus/ground-truth/cell-edits.json');

const args = process.argv.slice(2);
const dir = args[0];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/model/tables/edits/analyse.ts <dir> [--fixture]');
}

/**
 * Every slide's frame in one saved deck, without the mark PowerPoint leaves on whatever it changed.
 */
function framesIn(name: string): readonly string[] {
  const zip = readZip(new Uint8Array(readFileSync(join(dir ?? '', `${name}.pptx`))));
  return PROBES.map((probe, index) => {
    const slide = entry(zip, `ppt/slides/slide${String(index + 1)}.xml`);
    const frame = /<p:graphicFrame>[\s\S]*<\/p:graphicFrame>/.exec(new TextDecoder().decode(slide));
    if (frame === null) throw new Error(`${probe.id}: ${name} holds no table`);
    return frame[0].replace(/<p:nvPr><p:extLst>[\s\S]*?<\/p:extLst><\/p:nvPr>/, '<p:nvPr/>');
  });
}

const [before, after] = [framesIn('edits-before'), framesIn('edits-after')];
for (const [name, frames] of [
  ['edits-before-2', before],
  ['edits-after-2', after],
] as const) {
  framesIn(name).forEach((frame, index) => {
    if (frame !== frames[index]) throw new Error(`${name}: ${PROBES[index]?.id ?? ''} differs`);
  });
}

/** The one cell an edit changed; whatever else PowerPoint wrote must be what it writes unasked. */
function changedIn(probe: Probe, index: number): Edited['saved'] {
  const [was, is] = [before[index] ?? '', after[index] ?? ''];
  if (aroundCells(was) !== aroundCells(is)) throw new Error(`${probe.id}: the table changed`);
  const cells = cellsOf(was);
  const changed = cellsOf(is).flatMap((row, r) =>
    row.flatMap((markup, c) => (cells[r]?.[c] === markup ? [] : [[r, c, markup] as const])),
  );
  const [one] = changed;
  if (one === undefined || changed.length > 1) {
    throw new Error(`${probe.id}: ${String(changed.length)} cells changed`);
  }
  return one;
}

const probes = PROBES.map((probe, index) => {
  const { id, asks, at, edit } = probe;
  const xml = frameXml(probe);
  const [written, saved] = [xml, after[index] ?? ''].map((table) => cellsOf(table)[at[0]] ?? []);
  const row = written!.length === saved!.length ? {} : { row: saved!.map(spansOf) };
  return { id, asks, xml, at, edit, saved: changedIn(probe, index), ...row };
});

const show = args.indexOf('--show');
if (show >= 0) {
  const probe = probes.find(({ id }) => id === args[show + 1]);
  if (probe === undefined) throw new Error(`no probe ${args[show + 1] ?? ''}`);
  const [row, col, markup] = probe.saved;
  const was = heldAt(probe.xml, row, col) ?? { fill: '', paragraphs: [] };
  console.log(markup);
  console.log('PowerPoint', JSON.stringify(holdingOf(markup), null, 1));
  console.log('predicted ', JSON.stringify(predict(was, probe.edit, WINNERS), null, 1));
}

const scores: Record<string, Record<string, string>> = {};
const wrong: string[] = [];
for (const question of Object.keys(RIVALS) as Question[]) {
  const asked = probes.filter(({ asks }) => asks === question);
  const line: Record<string, string> = {};
  for (const [reading, fitted] of scoresOf(question, asked)) {
    const score = `${String(fitted)}/${String(asked.length)}`;
    line[reading] = score;
    const wins = reading === WINNERS[question];
    if (wins !== (fitted === asked.length)) wrong.push(`${question}: ${reading} ${score}`);
  }
  for (const probe of asked) {
    if (!fits(probe, WINNERS)) wrong.push(`  ${probe.id} is not as predicted`);
  }
  scores[question] = line;
}
console.log(scores);
if (wrong.length > 0) throw new Error(`the rules do not hold:\n${wrong.join('\n')}`);

if (args.includes('--fixture')) {
  const session = JSON.parse(readFileSync(join(dir, 'edits-session.json'), 'utf8')) as {
    version: string;
    build: string;
  };
  writeFileSync(
    FIXTURE,
    fixtureJson({
      $comment:
        'Experiment C14: what PowerPoint saved after editing one cell of each table. `xml` is the ' +
        'table as written, `at` the position edited, `saved` the cell that changed and its markup. ' +
        'ADR 0070 has the analysis.',
      measuredOn: `PowerPoint ${session.version} (${session.build}), Windows 11`,
      findings: scores,
      probes,
    }),
  );
  console.log(`wrote ${FIXTURE}`);
}
