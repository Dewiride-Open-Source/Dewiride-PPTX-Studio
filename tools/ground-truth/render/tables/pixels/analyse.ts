/**
 * Experiment C12, step 3 - score every rule against every pixel PowerPoint drew.
 *
 * ```
 * node tools/ground-truth/render/tables/pixels/analyse.ts <dir> [--fixture]
 * ```
 *
 * Each question's rule and its rivals are scored on that question's probes with every other rule at
 * its winner. Throws unless each winner fits all of its probes and each rival misses one.
 */

import { mkdirSync, readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { repoPath } from '../../../../repo/root.ts';
import { fixtureJson } from '../../../lib/json.ts';
import { readPng, type PackedBitmap } from '../../../lib/png.ts';
import { leastEitherWay, type Picture } from '../../../lib/raster.ts';
import { bordersOf, diagonalsOf, type Pen } from '../borders/models.ts';
import { ORIGIN, type Sketch } from '../borders/probes.ts';
import { draw, hatchedPixels, RIVALS, unclearOf, WINNERS, type Rules } from './models.ts';
import {
  ASKED_OF,
  EXPORT_WIDTHS,
  PATTERN_WIDTH,
  PROBES,
  SLIDE_WIDTH,
  type Deck,
  type Probe,
  type Question,
} from './probes.ts';

/** Where each deck has a fixture of its own. */
const FIXTURES = 'corpus/ground-truth/table-pixels';
/** What the tables of each deck are, for its fixture. */
const HELD: Readonly<Record<Deck, string>> = {
  pen: 'tables with borders from none to 2.25 points wide',
  kinds: 'tables with thin borders that are dashed, compound, half clear or a gradient',
  inset: 'tables with borders and diagonals of an inset pen',
  ends: 'tables with borders of each cap',
  heads: 'tables whose lines have heads',
  least: 'tables with borders no wider than a unit, or little more, that have dashes or heads',
  place: 'tables with wider borders',
  corner:
    'tables with borders of two points, each as many EMU past a whole point as its name ends in',
  slant: 'tables with diagonals',
  brush: 'tables whose lines have a gradient or a pattern, which is of one grey throughout',
  fillEdge: 'tables with fills',
  fillCorner:
    'tables with fills, each the part of a point and the EMU past a whole one that its name ends in: that many EMU past the centre of a pixel 960 pixels wide from half a point, 1920 wide from a quarter, and 3840 wide from an eighth',
  pattern: 'tables, shapes, groups and lines with a pattern',
};
const FORMAT =
  '"scans" has the greys across each edge of a table half way along a cell: where the edge lies, the first pixel read, then a grey for each pixel. "tips" has the pixels about six of its lines\' ends, or about the start of its level line and the end of its upright one where those are all it has, "ends" those about each end of each diagonal, the falling one from its start and then the rising one, and "patches" the middle of everything with a pattern, 1280 pixels wide. A square of pixels is its left, its top and its side, then its greys row by row in hex, a run of one as the grey, a star and how many. A width is left out where a corner lies so near where its keeping turns that PowerPoint may keep it either way.';

interface DeckReading {
  readonly id: string;
  readonly deck: string;
  readonly opened: boolean;
  readonly repaired: boolean | null;
  readonly session: { readonly version: string; readonly build: string };
  readonly pictures: readonly {
    readonly slide: number;
    readonly width: number;
    readonly png: string;
  }[];
}

const args = process.argv.slice(2);
const dir = args[0];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/render/tables/pixels/analyse.ts <dir> [--fixture]');
}

const read = (id: string): DeckReading =>
  JSON.parse(readFileSync(join(dir, 'readings', `${id}.json`), 'utf8')) as DeckReading;
const again = read('again');
const decks = new Map([...new Set(PROBES.map(({ asks }) => asks))].map((id) => [id, read(id)]));
for (const [id, deck] of decks) {
  if (!deck.opened || deck.repaired !== false) throw new Error(`${id} did not open as written`);
  if (deck.session.build !== again.session.build) throw new Error(`${id} is another build's`);
}
const first = [...decks.values()].find(({ deck }) => deck === again.deck);
again.pictures.forEach(({ png }, i) => {
  const before = first?.pictures[i];
  const same =
    before !== undefined &&
    readFileSync(join(dir, png)).equals(readFileSync(join(dir, before.png)));
  if (!same) throw new Error(`${png} was not drawn the same twice in one session`);
});

const pictures = new Map<string, PackedBitmap>();
const pictureOf = ({ asks, slide }: Probe, width: number): PackedBitmap => {
  const one = decks.get(asks)?.pictures.find((p) => p.slide === slide && p.width === width);
  if (one === undefined) throw new Error(`no ${asks} slide ${String(slide)} at ${String(width)}`);
  const known = pictures.get(one.png) ?? readPng(readFileSync(join(dir, one.png)));
  pictures.set(one.png, known);
  return known;
};

/** Two greys this near are one: each figure over another is rounded once more. */
const WITHIN = 2;
const greyAt = (bitmap: PackedBitmap, x: number, y: number): number => bitmap.rgb(x, y) & 255;

/** How far a page is off PowerPoint's: every pixel's grey past what makes two greys one. */
function off(page: Picture, bitmap: PackedBitmap): number {
  let sum = 0;
  for (let i = 0; i < page.grey.length; i++) {
    const [x, y] = [page.left + (i % page.width), page.top + Math.floor(i / page.width)];
    sum += Math.max(0, Math.abs(greyAt(bitmap, x, y) - (page.grey[i] ?? 0)) - WITHIN);
  }
  return sum;
}

/* -------------------------------------------------------------------------- */
/* one line through the middle of a cell                                      */
/* -------------------------------------------------------------------------- */

interface Scan {
  /** Where the edge lies, and the first pixel read, in pixels. */
  readonly edge: number;
  readonly first: number;
  readonly greys: readonly number[];
}

const edgesOf = (sizes: readonly number[], from: number): number[] =>
  sizes.reduce<number[]>((all, size) => [...all, (all.at(-1) ?? 0) + size], [from]);
const round = (value: number): number => Math.round(value * 1000) / 1000;

/** The greys across every edge of a table, and one more pixel each side, half way along a cell. */
function scansOf(table: Sketch, scale: number, grey: (x: number, y: number) => number) {
  const { x, y } = table.origin ?? ORIGIN;
  const [xs, ys] = [edgesOf(table.cols, x), edgesOf(table.rows, y)];
  const middle = (edges: readonly number[]): number =>
    Math.floor((((edges[1] ?? 0) + (edges[2] ?? 0)) / 2) * scale);
  const scan = (edges: readonly number[], at: (v: number) => number): Scan[] =>
    edges.map((points) => {
      const edge = round(points * scale);
      const reach = Math.ceil(3.5 * scale) + 1;
      const greys = Array.from({ length: 2 * reach + 1 }, (_, i) =>
        at(Math.floor(edge) - reach + i),
      );
      let [from, to] = [0, greys.length];
      while (to - from > 2 && greys[from + 1] === greys[from]) from += 1;
      while (to - from > 2 && greys[to - 2] === greys[to - 1]) to -= 1;
      return { edge, first: Math.floor(edge) - reach + from, greys: greys.slice(from, to) };
    });
  return {
    across: scan(xs, (v) => grey(v, middle(ys))),
    down: scan(ys, (v) => grey(middle(xs), v)),
  };
}

/** Greys in hex, a run of one as the grey, a star and how many. */
function runsOf(greys: readonly number[]): string {
  const runs: [grey: number, count: number][] = [];
  for (const grey of greys) {
    const last = runs.at(-1);
    if (last?.[0] === grey) last[1] += 1;
    else runs.push([grey, 1]);
  }
  const hex = (grey: number): string => grey.toString(16).padStart(2, '0');
  return runs
    .map(([grey, count]) => (count === 1 ? hex(grey) : `${hex(grey)}*${String(count)}`))
    .join(' ');
}

/** A square of a picture. */
function patchAt(bitmap: PackedBitmap, left: number, top: number, side: number) {
  const greys = Array.from({ length: side * side }, (_, i) =>
    greyAt(bitmap, left + (i % side), top + Math.floor(i / side)),
  );
  return { left, top, side, greys: runsOf(greys) };
}

/** How many pixels of a pattern the fixture keeps, each way. */
const PATCH = 16;

/** The middle of everything a probe fills with a pattern. */
function patchesOf(probe: Probe) {
  const bitmap = pictureOf(probe, PATTERN_WIDTH);
  const first = (from: number, to: number): number =>
    Math.round((((from + to) / 2) * PATTERN_WIDTH) / SLIDE_WIDTH) - PATCH / 2;
  return probe.hatched.map(({ box: [l, t, r, b] }) =>
    patchAt(bitmap, first(l, r), first(t, b), PATCH),
  );
}

/** How far past half a pen the fixture keeps of the pixels about a line's end. */
const PAST_PEN = 2;
/** How wide a pen is about its line, in points: an inset one is one side of twice its width. */
const widthRound = ({ w, line }: Pen): number => (line.algn === 'in' ? 2 : 1) * w;

/**
 * The pixels about where the first inner border each way ends, and about two of the table's
 * corners.
 */
function tipsOf(probe: Probe, table: Sketch, width: number) {
  const scale = width / SLIDE_WIDTH;
  const { x, y } = table.origin ?? ORIGIN;
  const [xs, ys] = [edgesOf(table.cols, x), edgesOf(table.rows, y)];
  const widest = Math.max(...bordersOf(table).map(({ stroke }) => widthRound(stroke.pen)));
  const reach = Math.ceil((widest * scale) / 2) + PAST_PEN;
  const at = (edges: readonly number[], k: number): number =>
    Math.floor((edges.at(k) ?? NaN) * scale) - reach;
  return [
    [0, 0],
    [0, 1],
    [1, 0],
    [-1, 1],
    [1, -1],
    [-1, -1],
  ].map(([col = 0, row = 0]) =>
    patchAt(pictureOf(probe, width), at(xs, col), at(ys, row), 2 * reach + 1),
  );
}

/** How far past where a head or a square cap reaches the fixture keeps of a line's end, in pixels. */
const PAST_END = 3;
/** The pens each size of head is long, and those the first dashes after one are. */
const HEAD_PENS = { sm: 2, med: 3, lg: 5 };
const DASH_PENS = 8;

/** How far from its end a line has its head and its first dashes, in pixels. */
function markedOver(pen: Pen, scale: number): number {
  const { headEnd, dash } = pen.line;
  const pens = (headEnd === null ? 0 : HEAD_PENS[headEnd.len]) + (dash === null ? 0 : DASH_PENS);
  return Math.ceil(pens * Math.max(widthRound(pen), 2) * scale);
}

/** The pixels about the start of a table's level line and about the end of its upright one. */
function marksOf(probe: Probe, table: Sketch, width: number) {
  const scale = width / SLIDE_WIDTH;
  const [level, upright] = ['h', 'v'].map((axis) =>
    bordersOf(table).find(({ stroke }) => stroke.axis === axis),
  );
  if (level === undefined || upright === undefined) {
    throw new Error(`${probe.id} has no line each way`);
  }
  const over = markedOver(level.stroke.pen, scale);
  const side = over + 2 * PAST_END;
  const at = (points: number, back: number): number => Math.floor(points * scale) - back;
  const across = Math.floor(side / 2);
  const bitmap = pictureOf(probe, width);
  return [
    patchAt(bitmap, at(level.stroke.from, PAST_END), at(level.middle, across), side),
    patchAt(bitmap, at(upright.middle, across), at(upright.stroke.to, over + PAST_END), side),
  ];
}

/** The pixels about each end of each diagonal of a table. */
function endsOf(probe: Probe, table: Sketch, width: number) {
  const scale = width / SLIDE_WIDTH;
  return diagonalsOf(table).flatMap(({ pen, from, to }) => {
    const cap = Math.ceil(widthRound(pen) * scale * Math.SQRT1_2);
    const reach = Math.max(cap, probe.asks === 'heads' ? markedOver(pen, scale) : 0) + PAST_END;
    return [from, to].map(([x, y]) =>
      patchAt(
        pictureOf(probe, width),
        Math.floor(x * scale) - reach,
        Math.floor(y * scale) - reach,
        2 * reach + 1,
      ),
    );
  });
}

/* -------------------------------------------------------------------------- */
/* corners where their keeping turns                                          */
/* -------------------------------------------------------------------------- */

/** The decks that find where a corner's keeping turns, whose own are kept as the rule says. */
const LADDERS: readonly Deck[] = ['corner', 'fillCorner'];
const turningOf = ({ asks, table }: Probe, scale: number, rules: Rules): number[] =>
  table === null || LADDERS.includes(asks) ? [] : unclearOf(table, scale, rules);
const isClear = (probe: Probe, width: number): boolean =>
  turningOf(probe, width / SLIDE_WIDTH, WINNERS).length === 0;
/** The pictures that may fit either way, which no fixture has. */
const unclear = PROBES.flatMap((probe) =>
  EXPORT_WIDTHS.filter((width) => !isClear(probe, width)).map((width) => ({
    probe,
    width,
    name: `${probe.id} at ${String(width)}`,
  })),
);

/* -------------------------------------------------------------------------- */
/* the scores                                                                 */
/* -------------------------------------------------------------------------- */

function fits(probe: Probe, rules: Rules): boolean {
  if (probe.asks === 'pattern') {
    const bitmap = pictureOf(probe, PATTERN_WIDTH);
    return probe.hatched.every((area) => {
      for (const [x, y, grey] of hatchedPixels(area, rules.pattern)) {
        if (Math.abs(greyAt(bitmap, x, y) - grey) > WITHIN) return false;
      }
      return true;
    });
  }
  return EXPORT_WIDTHS.every((width) => {
    const scale = width / SLIDE_WIDTH;
    const { table } = probe;
    if (table === null) throw new Error(`${probe.id} is not a table`);
    const bitmap = pictureOf(probe, width);
    const turning = turningOf(probe, scale, rules);
    if (turning.length === 0) return off(draw(table, scale, rules), bitmap) === 0;
    // A reading that keeps corners another way is not asked where the winner's keeping turns.
    if (rules.corner !== WINNERS.corner) return true;
    return leastEitherWay(turning, (keep) => off(draw(table, scale, rules, keep), bitmap)) === 0;
  });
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
  const probes = PROBES.filter((probe) => ASKED_OF[question].includes(probe.asks));
  const total = String(probes.length);
  const missed = probes.filter((probe) => !fits(probe, WINNERS));
  for (const probe of missed) wrong.push(`${question}: ${probe.id} is not as predicted`);
  const scores: Record<string, string> = {};
  for (const rival of rivals) {
    const n = probes.filter((probe) => fits(probe, { ...WINNERS, [question]: rival })).length;
    scores[rival] = `${String(n)}/${total}`;
    if (n === probes.length) wrong.push(`${question}: ${rival} fits every probe too`);
  }
  const won = `${String(probes.length - missed.length)}/${total}`;
  findings.push({ question, winner: WINNERS[question], fits: won, rivals: scores });
  const each = Object.entries(scores).map(([rival, score]) => `${rival} ${score}`);
  console.log(`${question.padEnd(9)} ${WINNERS[question].padEnd(14)} ${won}   ${each.join(', ')}`);
}
const otherWay = unclear.filter(
  ({ probe, width }) =>
    probe.table !== null &&
    off(draw(probe.table, width / SLIDE_WIDTH, WINNERS), pictureOf(probe, width)) > 0,
);
console.log(
  `left out, ${String(unclear.length)} pictures: ${unclear.map(({ name }) => name).join(', ')}`,
);
console.log(
  `of them, ${String(otherWay.length)} keep a corner the other way: ${otherWay.map(({ name }) => name).join(', ')}`,
);
if (wrong.length > 0) {
  throw new Error(`${String(wrong.length)} left unexplained:\n  ${wrong.join('\n  ')}`);
}

/** The decks whose tables are kept where their lines end, and how. */
const TIPS: { readonly [D in Deck]?: typeof tipsOf } = {
  ends: tipsOf,
  inset: tipsOf,
  brush: tipsOf,
  heads: marksOf,
  least: marksOf,
};

if (args.includes('--fixture')) {
  const packed = (scans: readonly Scan[]): number[][] =>
    scans.map(({ edge, first: from, greys }) => [edge, from, ...greys]);
  const measured = (probe: Probe) => {
    const { table } = probe;
    const written = { id: probe.id, asks: probe.asks, xml: probe.xml(2) };
    if (table === null || probe.asks === 'pattern') {
      return { ...written, patches: patchesOf(probe) };
    }
    const widths = EXPORT_WIDTHS.filter((width) => isClear(probe, width));
    if (diagonalsOf(table).length > 0) {
      const ends = widths.map((width) => ({ width, patches: endsOf(probe, table, width) }));
      return { ...written, ends };
    }
    const tips = TIPS[probe.asks];
    return {
      ...written,
      ...(tips === undefined
        ? {}
        : { tips: widths.map((width) => ({ width, patches: tips(probe, table, width) })) }),
      scans: widths.map((width) => {
        const bitmap = pictureOf(probe, width);
        const { across, down } = scansOf(table, width / SLIDE_WIDTH, (x, y) =>
          greyAt(bitmap, x, y),
        );
        return { width, across: packed(across), down: packed(down) };
      }),
    };
  };
  mkdirSync(repoPath(FIXTURES), { recursive: true });
  for (const [deck, held] of Object.entries(HELD) as [Deck, string][]) {
    const file = `${FIXTURES}/${deck.replace(/[A-Z]/g, (letter) => `-${letter.toLowerCase()}`)}.json`;
    writeFileSync(
      repoPath(file),
      fixtureJson({
        $comment: `C12, "${deck}": ${held}, as written and as PowerPoint drew them at five export widths. ${FORMAT} tools/ground-truth/render/tables/pixels.`,
        measuredOn: `PowerPoint ${again.session.version} build ${again.session.build}`,
        slideWidth: SLIDE_WIDTH,
        findings: findings.filter(({ question }) => ASKED_OF[question][0] === deck),
        probes: PROBES.filter(({ asks }) => asks === deck).map(measured),
      }),
    );
    console.log(`wrote ${file}`);
  }
}
