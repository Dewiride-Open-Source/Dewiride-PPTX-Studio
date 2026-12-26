/**
 * Experiment C13, step 3 - score every rule against what PowerPoint drew.
 *
 * ```
 * node tools/ground-truth/paint/line-ends/analyse.ts <dir> [--fixture] [--show <probe>,...]
 * ```
 *
 * Each question's rule and its rivals are scored on that question's probes with every other rule at
 * its winner. Throws unless each winner fits all of its probes and each rival misses one.
 */

import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { repoPath } from '../../../repo/root.ts';
import { readEmf } from '../../lib/emf.ts';
import { fixtureJson } from '../../lib/json.ts';
import { readPng, type PackedBitmap } from '../../lib/png.ts';
import { leastEitherWay, unclearIn, type Keep, type Picture } from '../../lib/raster.ts';
import { agrees, predict, RIVALS, WINNERS } from './models.ts';
import { pictureOf } from './pixels.ts';
import {
  ANSWERED_BY,
  isPictured,
  PROBES,
  shapeXml,
  slidesOf,
  type Fixture,
  type Point,
  type Probe,
  type Question,
} from './probes.ts';

const FIXTURES = 'corpus/ground-truth/line-ends';
/** What each fixture holds of its lines, and in what form. */
const HELD: Readonly<Record<Fixture, string>> = {
  figures:
    "one line per probe as written, and every figure PowerPoint painted of it but a plain stroke, in order: its corners in points from the shape's.",
  pixels:
    'lines a quarter of a pixel apart, or that something shows through, and the greys of their pixels in an export of one to the point.',
  thin: 'lines, bends and curves one pixel wide, and the greys of their pixels in an export of one to the point.',
  inset:
    'lines and outlines with an inset pen, and the greys of their pixels in an export of one to the point.',
  curved:
    'curves with an inset pen, and the greys of their pixels in an export of one to the point.',
};
/** The export is 600 units to the inch; a mark's edge sits half a unit past its coordinate. */
const POINTS_PER_UNIT = 72 / 600;

const args = process.argv.slice(2);
const dir = args[0];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/paint/line-ends/analyse.ts <dir> [--fixture]');
}

const round = (value: number): number => Math.round(value * 100) / 100;

const SLIDES = slidesOf(PROBES);
const fileOf = (pass: string, slide: number, kind: 'emf' | 'png'): Buffer =>
  readFileSync(join(dir, pass, `${String(slide).padStart(2, '0')}.${kind}`));

/** What one pass painted of each probe: its figures in order, in points from the shape's corner. */
function readPass(pass: string): ReadonlyMap<string, readonly (readonly Point[])[]> {
  const out = new Map<string, readonly (readonly Point[])[]>();
  SLIDES.forEach((slide, k) => {
    const { marks } = readEmf(fileOf(pass, k, 'emf'));
    for (const { probe, at, color } of slide.filter((one) => !isPictured(one.probe))) {
      // A filled polygon is outlined in its own colour, which adds nothing; a plain line is a
      // stroke.
      const own = marks.filter((mark) => mark.color === color && mark.kind !== 'stroke');
      const plain = marks.some(
        (mark) =>
          mark.color === color && mark.kind === 'stroke' && mark.width * POINTS_PER_UNIT > 0.2,
      );
      if (plain && probe.asks !== 'parts') throw new Error(`${probe.id} is drawn without its head`);
      out.set(
        probe.id,
        own.map(({ points }) =>
          points.map(([x, y]): Point => [
            round((x + 0.5) * POINTS_PER_UNIT - at[0]),
            round((y + 0.5) * POINTS_PER_UNIT - at[1]),
          ]),
        ),
      );
    }
  });
  return out;
}

const measured = readPass('first');
const again = readPass('again');
for (const { id } of PROBES) {
  if (JSON.stringify(measured.get(id)) !== JSON.stringify(again.get(id))) {
    throw new Error(`${id} was not drawn the same twice in one session`);
  }
}

/** Where each probe that is read off a picture is, and the picture. */
const pictured = new Map<string, { readonly at: Point; readonly bitmap: PackedBitmap }>();
SLIDES.forEach((slide, k) => {
  const placed = slide.filter((one) => isPictured(one.probe));
  if (placed.length === 0) return;
  const png = fileOf('first', k, 'png');
  if (!png.equals(fileOf('again', k, 'png'))) {
    throw new Error(`slide ${String(k)} was not pictured the same twice in one session`);
  }
  const bitmap = readPng(png);
  for (const { probe, at } of placed) pictured.set(probe.id, { at, bitmap });
});

/** Two greys this near are one. */
const WITHIN = 1;

/** A picture of a probe with PowerPoint's own greys in it. */
function exported(probe: Probe): Picture {
  const { at, bitmap } = pictured.get(probe.id) ?? {};
  if (at === undefined || bitmap === undefined) throw new Error(`${probe.id} has no picture`);
  const page = pictureOf(probe, at, WINNERS);
  const grey = page.grey.map(
    (_, i) => bitmap.rgb(page.left + (i % page.width), page.top + Math.floor(i / page.width)) & 255,
  );
  return { ...page, grey };
}

function pictures(probe: Probe, rules: typeof WINNERS): readonly [Picture, Picture] {
  const at = pictured.get(probe.id)?.at ?? [0, 0];
  return [exported(probe), pictureOf(probe, at, rules)];
}

/**
 * A picture fits when it is PowerPoint's with each corner that lies where its keeping turns kept
 * one way or the other.
 */
function fits(probe: Probe, rules: typeof WINNERS): boolean {
  if (!isPictured(probe)) return agrees(measured.get(probe.id) ?? [], predict(probe, rules));
  const at = pictured.get(probe.id)?.at ?? [0, 0];
  const theirs = exported(probe);
  const turning = unclearIn((keep) => {
    pictureOf(probe, at, rules, keep);
  });
  const off = (keep: Keep): number => {
    const ours = pictureOf(probe, at, rules, keep);
    const each = theirs.grey.map((grey, i) => Math.abs(grey - (ours.grey[i] ?? NaN)));
    return each.reduce((sum, one) => sum + Math.max(0, one - WITHIN), 0);
  };
  return leastEitherWay(turning, off) === 0;
}

const shown = args.indexOf('--show');
if (shown >= 0) {
  const line = (points: readonly Point[] | undefined): string =>
    (points ?? [])
      .slice(0, 12)
      .map((point) => point.map((v) => v.toFixed(2)).join(','))
      .join(' ');
  for (const id of (args[shown + 1] ?? '').split(',')) {
    const probe = PROBES.find((one) => one.id === id);
    if (probe === undefined) throw new Error(`no probe ${id}`);
    if (isPictured(probe)) {
      for (const { grey, width } of pictures(probe, WINNERS)) {
        const rows = Array.from({ length: grey.length / width }, (_, y) =>
          [...grey.slice(y * width, (y + 1) * width)].map((v) =>
            v === 255 ? '  .' : String(Math.round(v)).padStart(3),
          ),
        );
        console.log(
          rows
            .filter((row) => row.some((v) => v !== '  .'))
            .map((row) => row.join(' '))
            .join('\n'),
          '\n',
        );
      }
      continue;
    }
    const [a, b] = [measured.get(id) ?? [], predict(probe, WINNERS)];
    console.log(`${id}: PowerPoint, then predicted`);
    for (let i = 0; i < Math.max(a.length, b.length); i++) {
      console.log(`  ${line(a[i])}\n    ${line(b[i]?.points)}`);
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
  const total = String(probes.length);
  const won = probes.filter((probe) => fits(probe, WINNERS));
  for (const probe of probes) {
    if (!won.includes(probe)) wrong.push(`${question}: ${probe.id} is not as predicted`);
  }
  const scores: Record<string, string> = {};
  for (const rival of rivals) {
    const n = probes.filter((probe) => fits(probe, { ...WINNERS, [question]: rival })).length;
    scores[rival] = `${String(n)}/${total}`;
    if (n === probes.length) wrong.push(`${question}: ${rival} fits every probe too`);
  }
  const winner = WINNERS[question];
  findings.push({ question, winner, fits: `${String(won.length)}/${total}`, rivals: scores });
  const each = Object.entries(scores).map(([rival, score]) => `${rival} ${score}`);
  console.log(
    `${question.padEnd(6)} ${winner.padEnd(10)} ${String(won.length)}/${total}   ${each.join(', ')}`,
  );
}
if (wrong.length > 0) {
  throw new Error(`${String(wrong.length)} left unexplained:\n  ${wrong.join('\n  ')}`);
}

/**
 * The part of a picture that has ink in it, a row to a string of two hexadecimal digits a pixel.
 */
function inkOf({ left, top, width, height, grey }: Picture): object {
  const dark = [...grey.keys()].filter((i) => grey[i] !== 255);
  const [xs, ys] = [dark.map((i) => i % width), dark.map((i) => Math.floor(i / width))];
  const [x, y] = [Math.min(...xs), Math.min(...ys)];
  const [across, down] = [Math.max(...xs) - x + 1, Math.max(...ys) - y + 1];
  if (y + down > height) throw new Error('ink below the picture');
  const greys = Array.from({ length: down }, (_, row) =>
    [...grey.slice((y + row) * width + x, (y + row) * width + x + across)]
      .map((v) => v.toString(16).padStart(2, '0'))
      .join(''),
  );
  return { left: left + x, top: top + y, greys };
}

if (args.includes('--fixture')) {
  const session = JSON.parse(readFileSync(join(dir, 'session.json'), 'utf8')) as {
    version: string;
    build: string;
  };
  mkdirSync(repoPath(FIXTURES), { recursive: true });
  for (const [fixture, held] of Object.entries(HELD) as [Fixture, string][]) {
    const answers = ({ asks }: Probe): boolean => ANSWERED_BY[asks] === fixture;
    const lines = SLIDES.flat()
      .filter(({ probe }) => answers(probe))
      .map(({ probe, at }) => {
        const { id, asks } = probe;
        if (isPictured(probe)) {
          return { id, asks, xml: shapeXml(probe, 2, at, '000000'), ...inkOf(exported(probe)) };
        }
        const painted = (measured.get(id) ?? []).map((points) => points.flat());
        return { id, asks, xml: shapeXml(probe, 2, [0, 0], '333333'), painted };
      });
    const file = `${FIXTURES}/${fixture}.json`;
    writeFileSync(
      repoPath(file),
      fixtureJson({
        $comment: `C13, "${fixture}": ${held} tools/ground-truth/paint/line-ends.`,
        measuredOn: `PowerPoint ${session.version} build ${session.build}`,
        findings: findings.filter(({ question }) => ANSWERED_BY[question] === fixture),
        [isPictured(PROBES.find(answers) ?? { asks: 'head' }) ? 'pictures' : 'probes']: lines,
      }),
    );
    console.log(`wrote ${file}`);
  }
}
