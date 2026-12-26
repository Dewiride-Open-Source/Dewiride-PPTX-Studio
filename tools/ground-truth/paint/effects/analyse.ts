/**
 * Experiment C16, step 3 - score the readings of its questions against what PowerPoint painted.
 *
 * ```
 * node tools/ground-truth/paint/effects/analyse.ts <dir> [--fixture] [--show]
 * ```
 *
 * Throws unless the rule fits every probe of a question and each rival misses one.
 */

import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { repoPath } from '../../../repo/root.ts';
import { fixtureJson } from '../../lib/json.ts';
import { readPng } from '../../lib/png.ts';
import { COLORS, SPOTS, WHERE, type Box, type Colored, type Seen } from './models.ts';
import {
  CORNER,
  DRAWINGS,
  idOf,
  INNER,
  PROBES,
  probeXml,
  ROOM,
  slidesOf,
  THROWN,
  type Probe,
  type Question,
} from './probes.ts';

const FIXTURE = 'corpus/ground-truth/effects.json';
/** Pixels to the point. */
const SCALE = 2;
/** How far a pixel is from white, of 255, and is read as painted. */
const SEEN = 8;
/** A pixel, which an inset pen draws its outline larger by and its shadow does not (C13, `grown`). */
const WITHIN = 1 / SCALE;
/** How far a color may be from what is worked out, of 255: half a shade for each of three roundings. */
const SHADES = 1.5;

const args = process.argv.slice(2);
const dir = args[0];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/paint/effects/analyse.ts <dir> [--fixture] [--show]');
}

/** Whether the red of a probe is looked for, its shadow or its fills, and not all of its ink. */
const isRedAlone = ({ under, isRed }: Probe): boolean =>
  isRed === true || under.some((effect) => effect === 'thrown' || effect in INNER);

interface Painted {
  /** The rectangle in which something is seen, or `null` where nothing is. */
  readonly box: Box | null;
  /** The colors at the `SPOTS` of its question. */
  readonly colors: readonly number[];
}

const isColored = (asks: Question | null): asks is Colored => asks !== null && asks in SPOTS;

/** What one pass painted of each probe. */
function readPass(pass: string): ReadonlyMap<string, Painted> {
  return new Map(
    slidesOf(PROBES).flatMap((slide, k) => {
      const file = join(dir ?? '', pass, `${String(k).padStart(2, '0')}.png`);
      const bitmap = readPng(readFileSync(file));
      return slide.map(({ probe, at: [x, y] }) => {
        const [x0, y0] = [(x - CORNER[0]) * SCALE, (y - CORNER[1]) * SCALE];
        let [left, top, right, bottom] = [Infinity, Infinity, -Infinity, -Infinity];
        for (let down = y0; down < y0 + ROOM[1] * SCALE; down++) {
          for (let across = x0; across < x0 + ROOM[0] * SCALE; across++) {
            const color = bitmap.rgb(across, down);
            const [red, green] = [color >> 16, (color >> 8) & 255];
            if ((isRedAlone(probe) ? red : 255) - green <= SEEN) continue;
            [left, top] = [Math.min(left, across), Math.min(top, down)];
            [right, bottom] = [Math.max(right, across + 1), Math.max(bottom, down + 1)];
          }
        }
        const from = (edge: number, corner: number): number => edge / SCALE - corner;
        const middle = y + (DRAWINGS[probe.drawing]?.size[1] ?? NaN) / 2;
        const painted: Painted = {
          box: left > right ? null : [from(left, x), from(top, y), from(right, x), from(bottom, y)],
          colors: (isColored(probe.asks) ? SPOTS[probe.asks] : []).map((spot) =>
            bitmap.rgb((x + spot) * SCALE, middle * SCALE),
          ),
        };
        return [idOf(probe), painted] as const;
      });
    }),
  );
}

const measured = readPass('first');
if (measured.size !== PROBES.length) throw new Error('two probes have one name');
if (JSON.stringify([...measured]) !== JSON.stringify([...readPass('again')])) {
  throw new Error('two passes in one session were not drawn the same');
}
const paintedOf = (id: string): Painted => {
  const painted = measured.get(id);
  if (painted === undefined) throw new Error(`no probe ${id}`);
  return painted;
};
const seen: Seen = (drawing, under, isRed = false) =>
  paintedOf(idOf({ drawing, under, asks: null, ...(isRed ? { isRed: true as const } : {}) })).box;
if (args.includes('--show')) {
  for (const [id, { box }] of measured) console.log(id.padEnd(24), box?.join('  ') ?? 'nothing');
}

const isSame = (one: Box | null, other: Box | null): boolean =>
  one === null || other === null
    ? one === other
    : one.every((edge, i) => Math.abs(edge - (other[i] ?? NaN)) <= WITHIN);
const channels = (color: number): readonly number[] => [
  color >> 16,
  (color >> 8) & 255,
  color & 255,
];

/** Whether each reading of a question fits a probe, by the readings' names, the rule first. */
function fitsOf(question: Question): Readonly<Record<string, (probe: Probe) => boolean>> {
  if (!isColored(question)) {
    const readings = Object.entries(WHERE[question]);
    return Object.fromEntries(
      readings.map(([name, reading]) => [
        name,
        (probe: Probe) => isSame(reading(probe, seen), paintedOf(idOf(probe)).box),
      ]),
    );
  }
  return Object.fromEntries(
    Object.entries(COLORS[question]).map(([name, reading]) => [
      name,
      (probe: Probe) => {
        const { colors } = paintedOf(idOf(probe));
        return reading(probe).every((color, i) =>
          color.every((v, c) => Math.abs(v - (channels(colors[i] ?? NaN)[c] ?? NaN)) <= SHADES),
        );
      },
    ]),
  );
}

interface Finding {
  readonly question: Question;
  readonly winner: string;
  readonly fits: string;
  readonly rivals: Readonly<Record<string, string>>;
}

const findings: Finding[] = [];
const wrong: string[] = [];
for (const question of [...Object.keys(WHERE), ...Object.keys(COLORS)] as Question[]) {
  const probes = PROBES.filter(({ asks, isWider }) => asks === question && isWider !== true);
  const [rule = '', ...rivals] = Object.keys(fitsOf(question));
  const score = (name: string): string => {
    const missed = probes.filter((probe) => fitsOf(question)[name]?.(probe) !== true);
    if (name === rule) wrong.push(...missed.map((probe) => `${idOf(probe)} does not fit`));
    else if (missed.length === 0) wrong.push(`${question}: ${name} fits every probe too`);
    return `${String(probes.length - missed.length)}/${String(probes.length)}`;
  };
  const scores = Object.fromEntries(rivals.map((rival) => [rival, score(rival)]));
  findings.push({ question, winner: rule, fits: score(rule), rivals: scores });
  console.log(question.padEnd(8), rule, findings.at(-1)?.fits, JSON.stringify(scores));
}
for (const probe of PROBES.filter(({ isWider }) => isWider === true)) {
  const [ink, box] = [seen(probe.drawing, []), paintedOf(idOf(probe)).box];
  if (ink === null || box === null) throw new Error(`${idOf(probe)} paints nothing`);
  const past = [ink[0] - box[0], ink[1] - box[1], box[2] - ink[2], box[3] - ink[3]];
  if (Math.min(...past) < 0 || Math.max(...past) <= WITHIN) {
    wrong.push(`${idOf(probe)} is cut to what is painted`);
  }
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
        'C16: drawings plain and under effects, and the rectangle PowerPoint paints of each at two ' +
        "pixels to the point: its edges in points from the drawing's corner, or null where nothing is " +
        'seen. It is of the red alone where `isRedAlone`, which a shadow is, thrown ' +
        `${String(THROWN)} points to the right or inside. A probe that \`isWider\` is cut to more than ` +
        'is painted. Its `colors` are those at the `spots` of its question, points along its middle. ' +
        'tools/ground-truth/paint/effects.',
      measuredOn: `PowerPoint ${session.version} build ${session.build}`,
      findings,
      spots: SPOTS,
      probes: PROBES.map((probe) => {
        const { box, colors } = paintedOf(idOf(probe));
        const written = colors.map((color) => color.toString(16).padStart(6, '0').toUpperCase());
        return {
          id: idOf(probe),
          ...probe,
          isRedAlone: isRedAlone(probe),
          xml: probeXml(probe, 2, CORNER),
          painted: box,
          ...(isColored(probe.asks) ? { colors: written } : {}),
        };
      }),
    }),
  );
  console.log(`wrote ${FIXTURE}`);
}
