/**
 * Experiment C15, step 3 - score every rule against the outlines PowerPoint drew borders along.
 *
 * ```
 * node tools/ground-truth/paint/picture-borders/analyse.ts <dir> [--fixture] [--show <probe>,...]
 * ```
 *
 * Each question's rule and its rivals are scored on that question's probes with every other rule at
 * its winner. Throws unless each winner fits all of its probes and each rival misses one.
 */

import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { repoPath } from '../../../repo/root.ts';
import { readEmf } from '../../lib/emf.ts';
import { fixtureJson } from '../../lib/json.ts';
import { linesOf, RIVALS, WINNERS, type Line, type Rules } from './models.ts';
import { pictureXml, PROBES, slidesOf, type Point, type Probe, type Question } from './probes.ts';

const FIXTURE = 'corpus/ground-truth/picture-borders.json';
/** The export is 600 units to the inch; a line's middle is half a unit past its coordinate. */
const POINTS_PER_UNIT = 72 / 600;
/** The export draws on a 0.12 pt grid. */
const WITHIN = 0.13;

const args = process.argv.slice(2);
const dir = args[0];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/paint/picture-borders/analyse.ts <dir> [--fixture]');
}

type Corners = readonly Point[];
const round = (value: number): number => Math.round(value * 100) / 100;

const SLIDES = slidesOf(PROBES);

/** The lines one pass drew each probe's pen along, in points from the picture's corner. */
function readPass(pass: string): ReadonlyMap<string, readonly Corners[]> {
  return new Map(
    SLIDES.flatMap((slide, k) => {
      const file = join(dir ?? '', pass, `${String(k).padStart(2, '0')}.emf`);
      const { marks } = readEmf(readFileSync(file));
      return slide.map(({ probe, at, color }) => {
        const own = marks.filter((mark) => mark.color === color);
        const lines = own.map(({ points }) =>
          points.map(([x, y]): Point => [
            round((x + 0.5) * POINTS_PER_UNIT - at[0]),
            round((y + 0.5) * POINTS_PER_UNIT - at[1]),
          ]),
        );
        return [probe.id, lines] as const;
      });
    }),
  );
}

const measured = readPass('first');
const again = readPass('again');
for (const { id } of PROBES) {
  if ((measured.get(id) ?? []).length === 0) throw new Error(`${id} has no border`);
  if (JSON.stringify(measured.get(id)) !== JSON.stringify(again.get(id))) {
    throw new Error(`${id} was not drawn the same twice in one session`);
  }
}

/** How far a point is from a line. */
function offLine([x, y]: Point, points: Corners, closed: boolean): number {
  const ends = closed ? points : points.slice(0, -1);
  const each = ends.map(([ax, ay], i) => {
    const [bx, by] = points[(i + 1) % points.length] ?? [ax, ay];
    const [dx, dy] = [bx - ax, by - ay];
    const long = dx * dx + dy * dy;
    const t = long === 0 ? 0 : Math.max(0, Math.min(1, ((x - ax) * dx + (y - ay) * dy) / long));
    return Math.hypot(ax + t * dx - x, ay + t * dy - y);
  });
  return Math.min(...each);
}

/** How far a point is from the nearest corner of a line. */
const offCorners = ([x, y]: Point, points: Corners): number =>
  Math.min(...points.map(([u, v]) => Math.hypot(u - x, v - y)));

/** How far the furthest corner of either of two lines is from the other, or from its nearest corner. */
function apart({ points, closed }: Line, seen: Corners, byCorner: boolean): number {
  const off = (point: Point, line: Corners): number =>
    byCorner ? offCorners(point, line) : offLine(point, line, closed);
  return Math.max(
    ...points.map((point) => off(point, seen)),
    ...seen.map((point) => off(point, points)),
  );
}

/**
 * PowerPoint's outlines of a probe's borders, and how far they are from the ones the rules give: not at
 * all where it drew others. A flat path's line is one more where it is straight, and no figure if not.
 */
function compared(
  probe: Probe,
  rules: Rules,
): { readonly rings: readonly Corners[]; readonly off: number } {
  const left = [...(measured.get(probe.id) ?? [])];
  const rings: Corners[] = [];
  let most = 0;
  for (const line of linesOf(probe, rules)) {
    const [next] = left;
    // Where an arc is cut into curves is told by where the chords of those end.
    const off = next === undefined ? Infinity : apart(line, next, probe.asks === 'arcs');
    if (!line.border && off > WITHIN) continue;
    left.shift();
    if (!line.border || next === undefined) continue;
    rings.push(next);
    most = Math.max(most, off);
  }
  const all = linesOf(probe, rules).filter(({ border }) => border).length;
  return { rings, off: left.length === 0 && rings.length === all ? most : Infinity };
}
const fits = (probe: Probe, rules: Rules): boolean => compared(probe, rules).off <= WITHIN;

const shown = args.indexOf('--show');
if (shown >= 0) {
  const said = (points: Corners): string =>
    points.map((point) => point.map((v) => v.toFixed(2)).join(',')).join(' ');
  for (const id of (args[shown + 1] ?? '').split(',')) {
    const probe = PROBES.find((one) => one.id === id);
    if (probe === undefined) throw new Error(`no probe ${id}`);
    console.log(
      `${id}: ${compared(probe, WINNERS).off.toFixed(3)} off; PowerPoint's, then predicted`,
    );
    for (const line of measured.get(id) ?? []) console.log(`  ${said(line)}`);
    for (const { points } of linesOf(probe, WINNERS)) console.log(`    ${said(points)}`);
  }
  process.exit(0);
}

interface Finding {
  readonly question: string;
  readonly winner: string;
  readonly fits: string;
  readonly rivals: Readonly<Record<string, string>>;
}

const findings: Finding[] = [];
const wrong: string[] = [];
for (const [question, rivals] of Object.entries(RIVALS) as [Question, readonly string[]][]) {
  const probes = PROBES.filter((probe) => probe.asks === question);
  const total = String(probes.length);
  const missed = probes.filter((probe) => !fits(probe, WINNERS));
  for (const probe of missed) {
    wrong.push(`${question}: ${probe.id} is ${compared(probe, WINNERS).off.toFixed(3)} off`);
  }
  const scores: Record<string, string> = {};
  for (const rival of rivals) {
    const n = probes.filter((probe) => fits(probe, { ...WINNERS, [question]: rival })).length;
    scores[rival] = `${String(n)}/${total}`;
    if (n === probes.length) wrong.push(`${question}: ${rival} fits every probe too`);
  }
  const winner = WINNERS[question];
  const score = `${String(probes.length - missed.length)}/${total}`;
  findings.push({ question, winner, fits: score, rivals: scores });
  const each = Object.entries(scores).map(([rival, one]) => `${rival} ${one}`);
  console.log(`${question.padEnd(9)} ${winner.padEnd(12)} ${score}   ${each.join(', ')}`);
}
if (wrong.length > 0) {
  throw new Error(`${String(wrong.length)} left unexplained:\n  ${wrong.join('\n  ')}`);
}

if (args.includes('--fixture')) {
  const session = JSON.parse(readFileSync(join(dir, 'session.json'), 'utf8')) as {
    version: string;
    build: string;
  };
  writeFileSync(
    repoPath(FIXTURE),
    fixtureJson({
      $comment:
        'C15: pictures with a solid border, and the rings PowerPoint drew its pen along, in order: their ' +
        "corners in points from the picture's. A probe that `leaves` a way has a side of next to nothing " +
        'that goes so where an arc brings its run back to its start. ' +
        'tools/ground-truth/paint/picture-borders.',
      measuredOn: `PowerPoint ${session.version} build ${session.build}`,
      findings,
      probes: PROBES.map((probe) => {
        const { id, asks, leaves } = probe;
        return {
          id,
          asks,
          ...(leaves === undefined ? {} : { leaves }),
          xml: pictureXml(probe, 2, [0, 0], '333333'),
          rings: compared(probe, WINNERS).rings.map((points) => points.flat()),
        };
      }),
    }),
  );
  console.log(`wrote ${FIXTURE}`);
}
