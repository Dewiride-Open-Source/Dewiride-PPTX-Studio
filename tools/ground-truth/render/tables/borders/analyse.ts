/**
 * Experiment C11, step 3 - score every rule against what PowerPoint drew.
 *
 * ```
 * node tools/ground-truth/render/tables/borders/analyse.ts <dir> [--fixture] [--show <probe>,...]
 * ```
 *
 * Each question's rule and its rivals are scored on that question's probes with every other rule at
 * its winner. Throws unless each winner fits all of its probes and each rival misses one.
 */

import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { repoPath } from '../../../../repo/root.ts';
import { readEmf, type EmfMark, type EmfReading } from '../../../lib/emf.ts';
import { fixtureJson } from '../../../lib/json.ts';
import {
  agrees,
  predict,
  RAMP,
  RAMP_DOWN,
  RIVALS,
  WINNERS,
  type Painted,
  type Point,
} from './models.ts';
import { frameXml, HELD_IN, PROBES, type Fixture, type Probe, type Question } from './probes.ts';

const FIXTURES = 'corpus/ground-truth/table-borders';
/** What the tables of each fixture were drawn to ask. */
const HELD: Readonly<Record<Fixture, string>> = {
  lines: "where a table's borders and its diagonals start and end, and what they are drawn as",
  order: 'what of a table is painted over what, and what a gradient and a shadow are of',
};
/** The export is 600 units to the inch; a mark's edge sits half a unit past its coordinate. */
const POINTS_PER_UNIT = 72 / 600;
interface SlideReading {
  readonly probe: string;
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
  throw new Error('usage: tools/ground-truth/render/tables/borders/analyse.ts <dir> [--fixture]');
}

/** The rectangle a straight line with a pen covers. */
function covered(from: Point, to: Point, width: number, cap: number): Point[] {
  const length = Math.hypot(to[0] - from[0], to[1] - from[1]);
  const [ux, uy] = [(to[0] - from[0]) / length, (to[1] - from[1]) / length];
  const at = (end: Point, along: number, across: number): Point => [
    end[0] + ux * along - uy * across,
    end[1] + uy * along + ux * across,
  ];
  const half = width / 2;
  return [at(from, -cap, -half), at(to, cap, -half), at(to, cap, half), at(from, -cap, half)];
}

const boxAround = (points: readonly Point[]): Point[] => {
  const xs = points.map(([x]) => x);
  const ys = points.map(([, y]) => y);
  const [l, t, r, b] = [Math.min(...xs), Math.min(...ys), Math.max(...xs), Math.max(...ys)];
  return [
    [l, t],
    [r, t],
    [r, b],
    [l, b],
  ];
};

function figureOf(mark: EmfMark): Painted[] {
  const points = mark.points.map(([x, y]): Point => [
    (x + 0.5) * POINTS_PER_UNIT,
    (y + 0.5) * POINTS_PER_UNIT,
  ]);
  if (mark.kind === 'fill') return [{ ink: mark.color, corners: points }];
  if (mark.kind === 'path') return [{ ink: mark.color, corners: boxAround(points) }];
  const width = mark.width * POINTS_PER_UNIT;
  const cap = mark.cap === 'flat' ? 0 : width / 2;
  return points
    .slice(1)
    .map((to, i) => ({ ink: mark.color, corners: covered(points[i] as Point, to, width, cap) }));
}

const widthOf = (corners: readonly Point[]): number => {
  const xs = corners.map(([x]) => x);
  return Math.max(...xs) - Math.min(...xs);
};

/**
 * Strips from red to blue as the one figure they make; a new one starts where the red comes back.
 */
function ramped(painted: readonly Painted[]): Painted[] {
  const out: Painted[] = [];
  let red = -1;
  for (const one of painted) {
    const strip = 'ink' in one ? /^(..)00(..)$/.exec(one.ink) : null;
    if (strip === null || !('ink' in one)) {
      out.push(one);
      red = -1;
      continue;
    }
    const level = parseInt(strip[1] ?? '', 16);
    const last = out.at(-1);
    if (red >= level && last !== undefined && 'ink' in last) {
      const corners = boxAround([...last.corners, ...one.corners]);
      // Each strip is as wide as the ramp is where it runs down.
      const isDown = widthOf(corners) === widthOf(one.corners);
      out[out.length - 1] = { ink: isDown ? RAMP_DOWN : RAMP, corners };
    } else out.push({ ink: RAMP, corners: boxAround(one.corners) });
    red = level;
  }
  return out;
}

/**
 * PowerPoint draws the outline of each polygon it fills, in the same colour, which adds nothing.
 */
const outlines = (mark: EmfMark, before: EmfMark | undefined): boolean =>
  mark.kind === 'stroke' && before?.kind === 'fill' && before.index === mark.index;

/** Everything a slide paints but its white page, in the order it is painted. */
function paintedOn(probe: Probe, emf: EmfReading): Painted[] {
  const page = emf.marks.find((mark) => mark.kind === 'fill' && mark.color === 'FFFFFF');
  const all: { index: number; painted: readonly Painted[] }[] = [
    ...emf.marks
      .filter((mark, i) => mark !== page && !outlines(mark, emf.marks[i - 1]))
      .map((mark) => ({ index: mark.index, painted: figureOf(mark) })),
    ...emf.texts
      .filter(({ text }) => text.trim() !== '')
      .map(({ index, text }) => ({ index, painted: [{ text: text.trim() }] })),
  ];
  const painted = all.sort((a, b) => a.index - b.index).flatMap((one) => one.painted);
  return frameXml(probe).includes('<a:gradFill>') ? ramped(painted) : painted;
}

const read = (id: string): DeckReading =>
  JSON.parse(readFileSync(join(dir, 'readings', `${id}.json`), 'utf8')) as DeckReading;
const probeOf = (id: string): Probe => {
  const probe = PROBES.find((one) => one.id === id);
  if (probe === undefined) throw new Error(`no probe ${id}`);
  return probe;
};
const drawn = (slide: SlideReading): Painted[] =>
  paintedOn(probeOf(slide.probe), readEmf(readFileSync(join(dir, slide.emf))));

const inputs = JSON.parse(readFileSync(join(dir, 'borders-inputs.json'), 'utf8')) as {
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

const measured = new Map<string, Painted[]>();
for (const { id } of inputs.decks) {
  if (id === 'control') continue;
  const deck = read(id);
  if (!deck.opened || deck.repaired !== false) throw new Error(`${id} did not open as written`);
  if (deck.session.build !== control.session.build) throw new Error(`${id} is another build's`);
  for (const slide of deck.slides) measured.set(slide.probe, drawn(slide));
}

const round = (value: number): number => Math.round(value * 1000) / 1000;
const show = (painted: readonly Painted[]): string[] =>
  painted.map((one) =>
    'text' in one
      ? `"${one.text}"`
      : `${one.ink} ${one.corners.map((corner) => corner.map((v) => v.toFixed(2)).join(',')).join(' ')}`,
  );

const shown = args.indexOf('--show');
if (shown >= 0) {
  for (const id of (args[shown + 1] ?? '').split(',')) {
    const [a, b] = [show(measured.get(id) ?? []), show(predict(probeOf(id), WINNERS))];
    console.log(`${id}: PowerPoint | predicted`);
    for (let i = 0; i < Math.max(a.length, b.length); i++) {
      console.log(`  ${(a[i] ?? '-').padEnd(66)} | ${b[i] ?? '-'}`);
    }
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
    probes.filter((probe) => agrees(measured.get(probe.id) ?? [], predict(probe, rules)));
  const won = fits(WINNERS);
  const total = String(probes.length);
  const scores: Record<string, string> = {};
  for (const rival of rivals) {
    const n = fits({ ...WINNERS, [question]: rival }).length;
    scores[rival] = `${String(n)}/${total}`;
    if (n === probes.length) wrong.push(`${question}: ${rival} fits every probe too`);
  }
  for (const probe of probes) {
    if (!won.includes(probe)) wrong.push(`${question}: ${probe.id} is not as predicted`);
  }
  findings.push({
    question,
    winner: WINNERS[question],
    fits: `${String(won.length)}/${total}`,
    rivals: scores,
  });
  const each = Object.entries(scores).map(([rival, score]) => `${rival} ${score}`);
  console.log(
    `${question.padEnd(10)} ${WINNERS[question].padEnd(12)} ${String(won.length)}/${total}   ${each.join(', ')}`,
  );
}
if (wrong.length > 0) {
  throw new Error(`${String(wrong.length)} left unexplained:\n  ${wrong.join('\n  ')}`);
}

if (args.includes('--fixture')) {
  mkdirSync(repoPath(FIXTURES), { recursive: true });
  for (const [fixture, held] of Object.entries(HELD) as [Fixture, string][]) {
    const file = `${FIXTURES}/${fixture}.json`;
    writeFileSync(
      repoPath(file),
      fixtureJson({
        $comment: `C11, "${fixture}": ${held}. One table per probe as written, and every figure PowerPoint painted of it, in order: a colour and its corners in points on the slide, or a text. tools/ground-truth/render/tables/borders.`,
        measuredOn: `PowerPoint ${control.session.version} build ${control.session.build}`,
        findings: findings.filter(({ question }) => HELD_IN[question] === fixture),
        probes: PROBES.filter(({ asks }) => HELD_IN[asks] === fixture).map((probe) => ({
          id: probe.id,
          asks: probe.asks,
          xml: frameXml(probe),
          painted: (measured.get(probe.id) ?? []).map((one) =>
            'text' in one ? [one.text] : [one.ink, ...one.corners.flat().map(round)],
          ),
        })),
      }),
    );
    console.log(`wrote ${file}`);
  }
}
