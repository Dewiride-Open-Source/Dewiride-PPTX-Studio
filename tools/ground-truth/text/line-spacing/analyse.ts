/**
 * Experiment T15, step 4 - score every reading of a spaced line and write the fixture.
 *
 * ```
 * node tools/ground-truth/text/line-spacing/analyse.ts <work-dir> [--fixture]
 * ```
 *
 * Throws unless the rule fits every probe of every face, every rival misses one, a table cell's text
 * lands where a text box's does, and only `OTHER_BOX`'s faces are divided by another box.
 */

import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { repoPath } from '../../../repo/root.ts';
import { readEmf } from '../../lib/emf.ts';
import { fixtureJson } from '../../lib/json.ts';
import {
  advanceOf,
  baseline,
  BASELINE_RIVALS,
  BODIES,
  BODY_RIVALS,
  BODY_WINNERS,
  bodyAttrs,
  bodyOf,
  bodyXml,
  FACES,
  HEIGHT,
  JUSTIFIED,
  justified,
  JUSTIFIED_RIVALS,
  LAST_LINE_RIVALS,
  lastLine,
  NATURAL,
  OTHER_BOX,
  OUTER,
  outer,
  OUTER_FACE,
  OUTER_RIVALS,
  outerBaselines,
  placed,
  PROBES,
  RIGHT,
  STACK_RIVALS,
  STACK_WINNERS,
  stackOf,
  STACKS,
  stackXml,
  TOP,
  type Baseline,
  type BodyQuestion,
  type BodyRules,
  type Box,
  type Drawn,
  type Justified,
  type LastLine,
  type Outer,
  type Probe,
  type StackQuestion,
  type StackRules,
} from './probes.ts';

const FIXTURE = repoPath('corpus/ground-truth/line-spacing.json');
/** The export's own unit, in points. */
const UNIT = 72 / 600;
/** How far a drawn baseline and a height from the object model may be off, in points. */
const DRAWN = UNIT * 1.1;
const REPORTED = 0.01;

const args = process.argv.slice(2);
const dir = args[0];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/text/line-spacing/analyse.ts <work-dir> [--fixture]');
}

interface DeckReading {
  readonly opened: boolean;
  readonly repaired: boolean | null;
  readonly session: { readonly version: string; readonly build: string };
  readonly slides: readonly {
    readonly emf: string;
    readonly block: number;
    readonly row: number;
  }[];
}

/** One probe as PowerPoint laid it out, in points. */
interface Row {
  readonly probe: Probe;
  /** The first baseline below the top of the text box, and of the cell. */
  readonly drop: number;
  readonly cellDrop: number;
  /** The last baseline above the bottom of a block anchored there. */
  readonly rise: number;
  readonly advance: number;
  /** Two lines' height in the text box, and in the cell. */
  readonly block: number;
  readonly cellBlock: number;
}

const deckReading = (name: string): DeckReading =>
  JSON.parse(readFileSync(join(dir, 'readings', `${name}.json`), 'utf8')) as DeckReading;

/** The slide's baselines by letter, each held to the face it was asked for. */
function lettersOf(emf: string, face: string): (letter: string) => number {
  const at = new Map<string, number>();
  for (const text of readEmf(readFileSync(join(dir ?? '', emf))).texts) {
    const letter = text.text.trim();
    if (!/^[A-F]$/.test(letter)) continue;
    if (text.font?.face !== face)
      throw new Error(`${emf}: ${letter} is in ${String(text.font?.face)}`);
    at.set(letter, text.origin[1] * UNIT);
  }
  return (letter) => {
    const value = at.get(letter);
    if (value === undefined) throw new Error(`${emf} drew no ${letter}`);
    return value;
  };
}

function slidesOf(name: string, probes: number): DeckReading['slides'] {
  const deck = deckReading(name);
  if (!deck.opened || deck.repaired !== false) throw new Error(`${name} did not open as written`);
  if (deck.slides.length !== probes) throw new Error(`${name} is not a slide a probe`);
  return deck.slides;
}

function rowsOf(name: string, face: string): readonly Row[] {
  const probes = PROBES.filter((probe) => probe.face === face);
  return slidesOf(name, probes.length).map((slide, i) => {
    const probe = probes[i] as Probe;
    const y = lettersOf(slide.emf, face);
    return {
      probe,
      drop: y('A') - TOP,
      cellDrop: y('E') - TOP,
      rise: TOP + HEIGHT - y('D'),
      advance: y('B') - y('A'),
      block: slide.block,
      cellBlock: slide.row,
    };
  });
}

const { chromium, boxes } = JSON.parse(readFileSync(join(dir, 'boxes.json'), 'utf8')) as {
  chromium: string;
  boxes: Readonly<Record<string, Box>>;
};
const CONTROL = 'Courier New';
if (
  JSON.stringify(rowsOf('control', CONTROL)) !== JSON.stringify(rowsOf('control-again', CONTROL))
) {
  throw new Error('the control was not laid out the same twice in one session');
}
const rows = FACES.flatMap((face) => rowsOf(face.toLowerCase().replaceAll(' ', '-'), face));
const outers = slidesOf('outer', OUTER.length).map((slide, i) => {
  const y = lettersOf(slide.emf, OUTER_FACE);
  return {
    probe: OUTER[i] as (typeof OUTER)[number],
    lines: [y('A') - TOP, y('B') - TOP] as const,
  };
});

const stacks = slidesOf('stacks', STACKS.length).map((slide, i) => ({
  probe: STACKS[i] as (typeof STACKS)[number],
  height: slide.block,
  lines: readEmf(readFileSync(join(dir, slide.emf)))
    .texts.filter((text) => text.text.trim() !== '')
    .map((text): [string, number] => [text.text, text.origin[1] * UNIT - TOP]),
}));

/** The right end of each drawn line, in points on the slide, from the top down. */
function endsOf(emf: string): readonly number[] {
  const ends = new Map<number, number>();
  for (const text of readEmf(readFileSync(join(dir ?? '', emf))).texts) {
    const across = text.dx.reduce((sum, advance) => sum + advance, 0) * Math.abs(text.transform[0]);
    const y = Math.round(text.origin[1]);
    ends.set(y, Math.max(ends.get(y) ?? 0, (text.origin[0] + across) * UNIT));
  }
  return [...ends].sort((a, b) => a[0] - b[0]).map(([, end]) => end);
}
const justifieds = slidesOf('justified', JUSTIFIED.length).map((slide, i) => ({
  probe: JUSTIFIED[i] as (typeof JUSTIFIED)[number],
  ends: endsOf(slide.emf),
}));

const bodies = slidesOf('bodies', BODIES.length).map((slide, i) => {
  const probe = BODIES[i] as (typeof BODIES)[number];
  return {
    probe,
    height: slide.block,
    drawn: readEmf(readFileSync(join(dir, slide.emf))).texts.map(({ text, origin }): Drawn => [
      text.trim(),
      ...placed(probe, origin[0] * UNIT, origin[1] * UNIT),
    ]),
  };
});

const near = (a: number, b: number, within: number): boolean => Math.abs(a - b) <= within;
const wrong: string[] = [];
const named = ({ probe: { face, size, spacing } }: Row): string =>
  `${face} ${String(size)}pt at ${'pct' in spacing ? `${String(spacing.pct)}%` : `${String(spacing.pts)}pt`}`;

/** The browser's box as a natural descent, in ems of a line 1.2 tall. */
const inBrowser = (face: string): number => {
  const { ascent, descent } = boxes[face] as Box;
  return (NATURAL * descent) / (ascent + descent);
};
/** What PowerPoint leaves below the baseline of a last line at single spacing. */
const inPowerPoint = (face: string): number => {
  const single = rows.find(
    ({ probe }) => probe.face === face && 'pct' in probe.spacing && probe.spacing.pct === 100,
  );
  if (single === undefined) throw new Error(`no single spacing for ${face}`);
  return (single.block - single.advance - single.drop) / single.probe.size;
};
const otherBox = FACES.filter((face) => !near(inBrowser(face), inPowerPoint(face), DRAWN / 40));
if (JSON.stringify(otherBox) !== JSON.stringify(OTHER_BOX)) {
  wrong.push(`divided by another box: ${otherBox.join(', ')}`);
}
const descentOf = (face: string): number =>
  OTHER_BOX.includes(face) ? inPowerPoint(face) : inBrowser(face);

interface Score {
  readonly fits: string;
  readonly rivals: Readonly<Record<string, string>>;
}

/** A rule and its rivals over every probe, each miss of the rule on the record. */
function score<One, Rule>(
  question: string,
  probes: readonly One[],
  name: (probe: One) => string,
  rule: Rule,
  rivals: Readonly<Record<string, Rule>>,
  holds: (probe: One, rule: Rule) => boolean,
): Score {
  const total = String(probes.length);
  for (const probe of probes.filter((one) => !holds(one, rule)))
    wrong.push(`${question}: ${name(probe)}`);
  const scores: Record<string, string> = {};
  for (const [rivalName, rival] of Object.entries(rivals)) {
    const n = probes.filter((probe) => holds(probe, rival)).length;
    scores[rivalName] = `${String(n)}/${total}`;
    if (n === probes.length) wrong.push(`${question}: ${rivalName} fits every probe too`);
  }
  const fits = `${String(probes.filter((probe) => holds(probe, rule)).length)}/${total}`;
  console.log(
    `${question.padEnd(9)} ${fits}   ${Object.entries(scores)
      .map((pair) => pair.join(' '))
      .join(', ')}`,
  );
  return { fits, rivals: scores };
}

const stackScores: Partial<Record<StackQuestion, Score>> = {};
const bodyScores: Partial<Record<BodyQuestion, Score>> = {};
const slack = (row: Row): number => (OTHER_BOX.includes(row.probe.face) ? DRAWN : REPORTED);
const questions = {
  lastLine: score<Row, LastLine>(
    'lastLine',
    rows,
    named,
    lastLine,
    LAST_LINE_RIVALS,
    (row, rule) => {
      const advance = advanceOf(row.probe);
      const { size, face } = row.probe;
      return near(row.block, (advance + rule(advance, descentOf(face))) * size, slack(row));
    },
  ),
  baseline: score<Row, Baseline>(
    'baseline',
    rows,
    named,
    baseline,
    BASELINE_RIVALS,
    (row, rule) => {
      const advance = advanceOf(row.probe);
      const { size, face } = row.probe;
      const descent = descentOf(face);
      const at = rule(advance, descent, lastLine(advance, descent), boxes[face] as Box);
      return near(row.drop, at * size, DRAWN);
    },
  ),
  outer: score<(typeof outers)[number], Outer>(
    'outer',
    outers,
    ({ probe }) => JSON.stringify(probe),
    outer,
    OUTER_RIVALS,
    ({ probe, lines }, rule) => {
      const [first, second] = outerBaselines(probe, rule, inBrowser(OUTER_FACE));
      return near(lines[0], first, DRAWN) && near(lines[1], second, DRAWN);
    },
  ),
  justified: score<(typeof justifieds)[number], Justified>(
    'justified',
    justifieds,
    ({ probe }) => probe.align,
    justified,
    JUSTIFIED_RIVALS,
    // A line of eight characters at 20 pt is far from the edge unless it was stretched to it.
    ({ probe, ends }, rule) =>
      rule(probe).every((full, i) => near(ends[i] ?? 0, RIGHT, 2) === full),
  ),
};
for (const [question, rivals] of Object.entries(STACK_RIVALS) as [
  StackQuestion,
  readonly string[],
][]) {
  const asked = (rule: string): StackRules => ({ ...STACK_WINNERS, [question]: rule });
  stackScores[question] = score<(typeof stacks)[number], string>(
    question,
    stacks.filter(({ probe }) => probe.asks === question),
    ({ probe }) => probe.id,
    STACK_WINNERS[question],
    Object.fromEntries(rivals.map((rival) => [rival, rival])),
    ({ probe, lines, height }, rule) => {
      const predicted = stackOf(probe, asked(rule), inBrowser(OUTER_FACE));
      return (
        near(predicted.height, height, REPORTED) &&
        predicted.lines.length === lines.length &&
        predicted.lines.every(
          ([text, y], i) => lines[i]?.[0] === text && near(lines[i][1], y, DRAWN),
        )
      );
    },
  );
}
for (const [question, rivals] of Object.entries(BODY_RIVALS) as [
  BodyQuestion,
  readonly string[],
][]) {
  const asked = (rule: string): BodyRules => ({ ...BODY_WINNERS, [question]: rule });
  bodyScores[question] = score<(typeof bodies)[number], string>(
    question,
    bodies.filter(({ probe }) => probe.asks === question),
    ({ probe }) => probe.id,
    BODY_WINNERS[question],
    Object.fromEntries(rivals.map((rival) => [rival, rival])),
    ({ probe, drawn, height }, rule) => {
      const predicted = bodyOf(probe, asked(rule), boxes);
      // A stacked glyph's advance and a shifted run's rise are each rounded before they are added.
      const within = ['column', 'mirrored', 'shared'].includes(question) ? DRAWN * 1.6 : DRAWN;
      return (
        (predicted.height === null || near(predicted.height, height, REPORTED)) &&
        predicted.drawn.length === drawn.length &&
        predicted.drawn.every(([text, along, across], i) => {
          const [seen, seenAlong, seenAcross] = drawn[i] as Drawn;
          return (
            seen === text &&
            (along === null || near(seenAlong ?? NaN, along, DRAWN)) &&
            near(seenAcross, across, within)
          );
        })
      );
    },
  );
}
for (const row of rows) {
  const { size, face } = row.probe;
  if (!near(row.advance, advanceOf(row.probe) * size, DRAWN)) wrong.push(`advance: ${named(row)}`);
  if (!near(row.rise, descentOf(face) * size, DRAWN * 2)) wrong.push(`bottom: ${named(row)}`);
  if (row.drop !== row.cellDrop || !near(row.block, row.cellBlock, REPORTED)) {
    wrong.push(`cell: ${named(row)}`);
  }
}
if (wrong.length > 0)
  throw new Error(
    `${String(wrong.length)} left unexplained:\n  ${wrong.slice(0, 20).join('\n  ')}`,
  );
console.log(`a cell's text lands where a text box's does, ${String(rows.length)} times`);

if (args.includes('--fixture')) {
  const { session } = deckReading('control');
  const round = (value: number, digits: number): number => Number(value.toFixed(digits));
  writeFileSync(
    FIXTURE,
    fixtureJson({
      $comment:
        "T15: two lines at one a:lnSpc, in points. drop is the first baseline below the top of the text, block both lines' height; a table cell gave the same. outer is two paragraphs with space before and after in a 500 pt body, both baselines below its top. stacks are paragraphs in the theme's Arial, each text drawn with its baseline, and the block's height. bodies are paragraphs of any face in a body of that width and those attributes, each text with where it starts along its line and its baseline across the lines, from the corner they start at. justified is two lines with a break between them and where each ends, in a body whose right edge is 220. tools/ground-truth/text/line-spacing.",
      measuredOn: `PowerPoint ${session.version} build ${session.build}, Chromium ${chromium}`,
      questions: { ...questions, ...stackScores, ...bodyScores },
      faces: FACES.map((face) => ({
        face,
        ...(boxes[face] as Box),
        ...(OTHER_BOX.includes(face) ? { dividedAt: round(inPowerPoint(face) / NATURAL, 4) } : {}),
      })),
      rows: rows.map(({ probe: { face, size, spacing }, drop, block }) => ({
        face,
        size,
        ...spacing,
        drop: round(drop, 2),
        block: round(block, 3),
      })),
      outer: outers.map(({ probe, lines }) => ({
        ...probe,
        lines: lines.map((line) => round(line, 2)),
      })),
      justified: justifieds.map(({ probe, ends }) => ({
        ...probe,
        ends: ends.map((end) => round(end, 1)),
      })),
      bodies: bodies.map(({ probe, drawn, height }) => ({
        id: probe.id,
        asks: probe.asks,
        width: probe.width,
        attrs: bodyAttrs(probe).trim(),
        xml: bodyXml(probe),
        ...(probe.vert === undefined ? { height: round(height, 3) } : {}),
        drawn: drawn.map(([text, along, across]) => [
          text,
          round(along ?? NaN, 2),
          round(across, 2),
        ]),
      })),
      stacks: stacks.map(({ probe, lines, height }) => ({
        id: probe.id,
        asks: probe.asks,
        xml: stackXml(probe),
        lines: lines.map(([text, y]) => [text, round(y, 2)]),
        height: round(height, 3),
      })),
    }),
  );
  console.log(`wrote ${FIXTURE}`);
}
