/**
 * Experiment C10, step 3 - score every rule against what PowerPoint drew.
 *
 * ```
 * node tools/ground-truth/render/tables/layout/analyse.ts <dir> [--fixture] [--show <probe>]
 * ```
 *
 * Each question's rule and its rivals are scored on that question's probes with every other rule at
 * its winner. Throws unless each winner fits all of its probes and each rival misses one.
 */

import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { repoPath } from '../../../../repo/root.ts';
import { readEmf, type EmfReading } from '../../../lib/emf.ts';
import { fixtureJson } from '../../../lib/json.ts';
import {
  agrees,
  predict,
  RIVALS,
  WINNERS,
  type DrawnCell,
  type DrawnLine,
  type Drawing,
} from './models.ts';
import { cellColor, frameXml, PROBES, type Probe, type Question } from './probes.ts';

const FIXTURE = repoPath('corpus/ground-truth/table-layout.json');
/** The export is 600 units to the inch; a mark's edge sits half a unit past its coordinate. */
const POINTS_PER_UNIT = 72 / 600;

interface SlideReading {
  readonly probe: string;
  readonly cols: readonly number[];
  readonly rows: readonly number[];
  readonly emf: string;
}

interface DeckReading {
  readonly id: string;
  readonly deck: string;
  readonly opened: boolean;
  readonly repaired: boolean | null;
  readonly session: { readonly version: string; readonly build: string };
  readonly slides: readonly SlideReading[];
}

const args = process.argv.slice(2);
const dir = args[0];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/render/tables/layout/analyse.ts <dir> [--fixture]');
}

/** The cells one slide paints, each found by the colour the probe gave it. */
function cellsDrawn(probe: Probe, emf: EmfReading): DrawnCell[] {
  const out: DrawnCell[] = [];
  probe.rows.forEach((_, row) => {
    probe.cols.forEach((__, col) => {
      const color = cellColor(row, col);
      const points = emf.marks
        .filter((mark) => mark.kind === 'fill' && mark.color === color)
        .flatMap((mark) => mark.points);
      if (points.length === 0) return;
      const at = (axis: 0 | 1): number[] =>
        points.map((point) => (point[axis] + 0.5) * POINTS_PER_UNIT);
      out.push({
        row,
        col,
        box: [Math.min(...at(0)), Math.min(...at(1)), Math.max(...at(0)), Math.max(...at(1))],
      });
    });
  });
  return out;
}

/**
 * The lines one slide draws: a line's text records joined where one starts as the last one ends.
 */
function linesDrawn(emf: EmfReading): DrawnLine[] {
  const out: (DrawnLine & { readonly end: readonly [number, number] })[] = [];
  for (const text of emf.texts) {
    if (text.text.trim() === '') continue;
    const [a, b, , , ,] = text.transform;
    const scale = Math.hypot(a, b);
    const turn = (Math.round((Math.atan2(b, a) * 180) / Math.PI) + 360) % 360;
    const escaped = (360 - (text.font?.escapement ?? 0) / 10) % 360;
    const angle = (turn + escaped) % 360;
    const x = text.origin[0] * POINTS_PER_UNIT;
    const y = text.origin[1] * POINTS_PER_UNIT;
    const run = text.dx.reduce((sum, advance) => sum + advance, 0) * scale * POINTS_PER_UNIT;
    const radians = (angle * Math.PI) / 180;
    const end: readonly [number, number] = [
      x + run * Math.cos(radians),
      y + run * Math.sin(radians),
    ];
    const last = out.at(-1);
    if (
      last !== undefined &&
      last.turn === angle &&
      Math.hypot(last.end[0] - x, last.end[1] - y) < 0.3
    ) {
      out[out.length - 1] = { ...last, text: last.text + text.text, end };
    } else out.push({ text: text.text, x, y, turn: angle, end });
  }
  return out.map(({ text, x, y, turn }) => ({ text: text.trimEnd(), x, y, turn }));
}

/**
 * The slide's drawing, held to the object model, in the order `predict` lists it: cells and lines
 * by row, then column.
 */
function drawingOf(probe: Probe, slide: SlideReading, emf: EmfReading): Drawing {
  const lines = linesDrawn(emf);
  const wanted = predict(probe, WINNERS).lines.map((line) => line.text);
  // Lines of one text keep the order drawn; distinct texts are matched by name.
  const ordered: DrawnLine[] = [];
  const left = [...lines];
  for (const text of wanted) {
    const at = left.findIndex((line) => line.text === text);
    if (at >= 0) ordered.push(...left.splice(at, 1));
  }
  const cells = cellsDrawn(probe, emf);
  if (Object.values(probe.cells).every((cell) => cell.span === undefined)) {
    // The object model answers for a merged column with its cell's width, so only plain grids are
    // held to it.
    for (const { row, col, box } of cells) {
      const apart = Math.max(
        Math.abs(box[2] - box[0] - (slide.cols[col] ?? NaN)),
        Math.abs(box[3] - box[1] - (slide.rows[row] ?? NaN)),
      );
      if (!(apart < 0.02))
        throw new Error(`${probe.id}: ${String(row)},${String(col)} is not COM's size`);
    }
  }
  return { cells, lines: [...ordered, ...left] };
}

const read = (id: string): DeckReading =>
  JSON.parse(readFileSync(join(dir, 'readings', `${id}.json`), 'utf8')) as DeckReading;
const probeOf = (id: string): Probe => {
  const probe = PROBES.find((one) => one.id === id);
  if (probe === undefined) throw new Error(`no probe ${id}`);
  return probe;
};
const drawn = (slide: SlideReading): Drawing =>
  drawingOf(probeOf(slide.probe), slide, readEmf(readFileSync(join(dir, slide.emf))));

const inputs = JSON.parse(readFileSync(join(dir, 'layout-inputs.json'), 'utf8')) as {
  decks: { id: string }[];
};
const control = read('control');
const again = read('control-again');
control.slides.forEach((slide, i) => {
  const second = again.slides[i];
  // Parsed, not byte for byte: an EMF carries handles and padding of its own.
  if (second === undefined || JSON.stringify(drawn(slide)) !== JSON.stringify(drawn(second))) {
    throw new Error(`the control's ${slide.probe} was not drawn the same twice in one session`);
  }
});

const measured = new Map<string, Drawing>();
for (const { id } of inputs.decks) {
  if (id === 'control') continue;
  const deck = read(id);
  if (!deck.opened || deck.repaired !== false) throw new Error(`${id} did not open as written`);
  if (deck.session.build !== control.session.build) throw new Error(`${id} is another build's`);
  for (const slide of deck.slides) measured.set(slide.probe, drawn(slide));
}

const round = (value: number): number => Math.round(value * 1000) / 1000;
const show = (drawing: Drawing): string =>
  [
    ...drawing.cells.map(
      (c) => `  cell ${String(c.row)},${String(c.col)} ${c.box.map(round).join(' ')}`,
    ),
    ...drawing.lines.map(
      (l) => `  "${l.text}" ${String(round(l.x))} ${String(round(l.y))} @${String(l.turn)}`,
    ),
  ].join('\n');

const shown = args.indexOf('--show');
if (shown >= 0) {
  for (const id of (args[shown + 1] ?? '').split(',')) {
    const predicted = predict(probeOf(id), WINNERS);
    console.log(
      `${id}\nPowerPoint ${show(measured.get(id) as Drawing)}\npredicted  ${show(predicted)}`,
    );
  }
  process.exit(0);
}

interface Finding {
  readonly question: Question;
  readonly winner: string;
  readonly fits: string;
  readonly rivals: Readonly<Record<string, string>>;
}

const findings: Finding[] = [];
const wrong: string[] = [];
for (const [question, rivals] of Object.entries(RIVALS) as [Question, readonly string[]][]) {
  const probes = PROBES.filter((probe) => probe.asks === question);
  const fits = (rules: typeof WINNERS): Probe[] =>
    probes.filter((probe) => agrees(measured.get(probe.id) as Drawing, predict(probe, rules)));
  const won = fits(WINNERS);
  const total = String(probes.length);
  const scores: Record<string, string> = {};
  for (const rival of rivals) {
    const n = fits({ ...WINNERS, [question]: rival }).length;
    scores[rival] = `${String(n)}/${total}`;
    if (n === probes.length) wrong.push(`${question}: ${rival} fits every probe too`);
  }
  for (const probe of probes)
    if (!won.includes(probe)) wrong.push(`${question}: ${probe.id} is not as predicted`);
  findings.push({
    question,
    winner: WINNERS[question],
    fits: `${String(won.length)}/${total}`,
    rivals: scores,
  });
  console.log(
    `${question.padEnd(10)} ${WINNERS[question].padEnd(12)} ${String(won.length)}/${total}   ${Object.entries(
      scores,
    )
      .map(([rival, score]) => `${rival} ${score}`)
      .join(', ')}`,
  );
}
if (wrong.length > 0)
  throw new Error(`${String(wrong.length)} left unexplained:\n  ${wrong.join('\n  ')}`);

if (args.includes('--fixture')) {
  writeFileSync(
    FIXTURE,
    fixtureJson({
      $comment:
        'C10: one table per probe as written, and what PowerPoint drew of it. Points on the slide; a line is its text, its baseline start and its turn in degrees. tools/ground-truth/render/tables/layout.',
      measuredOn: `PowerPoint ${control.session.version} build ${control.session.build}`,
      findings,
      probes: PROBES.map((probe) => {
        const { cells, lines } = measured.get(probe.id) as Drawing;
        return {
          id: probe.id,
          asks: probe.asks,
          xml: frameXml(probe),
          cells: cells.map((cell) => [cell.row, cell.col, ...cell.box.map(round)]),
          lines: lines.map((line) => [line.text, round(line.x), round(line.y), line.turn]),
        };
      }),
    }),
  );
  console.log(`wrote ${FIXTURE}`);
}
