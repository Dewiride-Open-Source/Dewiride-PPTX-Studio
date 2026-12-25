/**
 * Experiment T15, step 4 - score every reading of a spaced line and write the fixture.
 *
 * ```
 * node tools/ground-truth/text/line-spacing/analyse.ts <work-dir> [--fixture] [--show <id>,<id>]
 * ```
 *
 * Throws unless the rule fits every probe of every face, every rival misses one, a table cell's text
 * lands where a text box's does, and only `OTHER_BOX`'s faces are divided by another box.
 * `--show` prints whole bodies as they were read beside what the rules predict.
 */

import { readFileSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { repoPath } from '../../../repo/root.ts';
import { readEmf, type EmfText } from '../../lib/emf.ts';
import { fixtureJson } from '../../lib/json.ts';
import {
  baseline,
  BASELINE_RIVALS,
  BODY_MODEL,
  BODY_RIVALS,
  bodyOf,
  joined,
  LAST_LINE_RIVALS,
  lastLine,
  outer,
  OUTER_RIVALS,
  outerBaselines,
  STACK_RIVALS,
  STACK_WINNERS,
  stackOf,
  type Baseline,
  type BodyModel,
  type Face,
  type FaceRule,
  type Glyph,
  type LastLine,
  type Outer,
  type Painted,
  type StackRules,
} from './models.ts';
import {
  advanceOf,
  BODIES,
  bodyAttrs,
  bodyXml,
  FACES,
  HEIGHT,
  NATURAL,
  OTHER_BOX,
  OUTER,
  OUTER_FACE,
  OWN_RULES,
  placed,
  PROBES,
  SHAPED,
  RULED_FACES,
  RULED_SIZE,
  STACKS,
  stackXml,
  TOP,
  type BodyProbe,
  type BodyQuestion,
  type Box,
  type Probe,
  type StackQuestion,
} from './probes.ts';

const FIXTURE = repoPath('corpus/ground-truth/line-spacing.json');
/** The export's own unit, in points. */
const UNIT = 72 / 600;
/** How far a drawn baseline and a height from the object model may be off, in points. */
const DRAWN = UNIT * 1.1;
const REPORTED = 0.01;
/** The same where a rise or a cell was rounded before it was added. */
const SUMMED = UNIT * 1.7;
/** How far apart two boxes that touch may be drawn, each end rounded on its own. */
const TOUCHING = UNIT * 2.5;
/** How far the sum of a line's advances may drift, each of them rounded to a whole unit. */
const DRIFT = 0.003;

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
  for (const [i, text] of readEmf(readFileSync(join(dir ?? '', emf))).texts.entries()) {
    // Once a session has drawn shaped text it draws a table's as glyph ids: the same letters in turn.
    const letter = text.glyphIndices ? 'ABCDEF'.charAt(i) : text.text.trim();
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

/** One string PowerPoint drew: where its first and last visible characters start, and its baseline. */
type Drawn = readonly [text: string, along: number, across: number, last: number];

/** A body's records with their characters, which a shaped run's holds as one glyph each. */
function spelled(probe: BodyProbe, texts: readonly EmfText[]): readonly EmfText[] {
  if (!texts.some(({ glyphIndices }) => glyphIndices)) return texts;
  const letters = probe.paras.flatMap(({ rows: lines }) =>
    lines.flatMap(({ runs }) => runs.flatMap((run) => [...run.text])),
  );
  let at = 0;
  return texts.map((record) => {
    const here = letters.slice(at, (at += record.dx.length));
    const text = here.join('');
    if (!record.glyphIndices && record.text !== text)
      throw new Error(`${probe.id} drew ${record.text} for ${text}`);
    return { ...record, text };
  });
}

function drawnOn(probe: BodyProbe, emf: string): readonly Drawn[] {
  return spelled(probe, readEmf(readFileSync(join(dir ?? '', emf))).texts).flatMap(
    ({ text, dx, origin, transform }): Drawn[] => {
      if (text.trim() === '') return [];
      /** Where the character that follows this much of the string starts. */
      const after = (length: number): readonly [number, number] => {
        const skipped = dx.slice(0, length).reduce((sum, advance) => sum + advance, 0);
        const x = origin[0] + skipped * transform[0];
        const y = origin[1] + skipped * transform[1];
        return placed(probe, x * UNIT, y * UNIT);
      };
      const [along, across] = after(text.length - text.trimStart().length);
      // An advance belongs to a code point, and a combining mark is placed by its face.
      const seen = [...text.replace(/[\s\p{M}]+$/u, '')];
      return [[text.trim(), along, across, after(seen.length - 1)[0]]];
    },
  );
}

/** What is painted on a body, its slide's own white aside. */
function paintedOn(probe: BodyProbe, emf: string): readonly Painted[] {
  const boxes = readEmf(readFileSync(join(dir ?? '', emf))).marks.flatMap((mark): Painted[] => {
    if (mark.kind !== 'fill' || mark.color === 'FFFFFF' || mark.points.length === 0) return [];
    // A polygon's points sit half a unit before the place they stand for.
    const corners = mark.points.map(([x, y]) => placed(probe, (x + 0.5) * UNIT, (y + 0.5) * UNIT));
    const spanOf = (axis: 0 | 1): readonly [number, number] => {
      const values = corners.map((corner) => corner[axis]);
      return [Math.min(...values), Math.max(...values)];
    };
    return [{ color: mark.color, along: spanOf(0), across: spanOf(1) }];
  });
  return joined(boxes, TOUCHING);
}

const bodies = (
  [
    ['bodies', BODIES],
    ['shaped', SHAPED],
  ] as const
).flatMap(([deck, probes]) =>
  slidesOf(deck, probes.length).map((slide, i) => {
    const probe = probes[i] as BodyProbe;
    return {
      probe,
      height: slide.block,
      drawn: drawnOn(probe, slide.emf),
      painted: paintedOn(probe, slide.emf),
    };
  }),
);

/** Where each ruled face's own rules lie, in ems from its baseline. */
const ownRules = new Map(
  slidesOf('rules', OWN_RULES.length).map((slide, i): [string, NonNullable<Face['rules']>] => {
    const probe = OWN_RULES[i] as BodyProbe;
    const [glyph] = drawnOn(probe, slide.emf);
    const [under, through] = paintedOn(probe, slide.emf);
    if (glyph === undefined || under === undefined || through === undefined)
      throw new Error(`${probe.id} has no rules`);
    // Stacked, a glyph is underlined down its left side and struck across, below its baseline.
    const [, baseline, side] = glyph;
    const ruleOf = (from: number, to: number): FaceRule => ({
      offset: from / RULED_SIZE,
      thickness: (to - from) / RULED_SIZE,
    });
    const [top, bottom] = through.along as readonly [number, number];
    return [
      RULED_FACES[i] as string,
      {
        underline: ruleOf(side - under.across[1], side - under.across[0]),
        strike: ruleOf(top - baseline, bottom - baseline),
      },
    ];
  }),
);
const faces: Readonly<Record<string, Face>> = Object.fromEntries(
  FACES.map((face) => [face, { box: boxes[face] as Box, rules: ownRules.get(face) }]),
);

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
/** Whether strings read off a slide are these characters, each starting and ending where they say. */
function spells(drawn: readonly Drawn[], glyphs: readonly Glyph[]): boolean {
  let at = 0;
  const starts = drawn.map(([text, along, across, last]) => {
    const visible = [...text.replace(/[\s\p{M}]/gu, '')];
    const chars = glyphs.slice(at, (at += visible.length));
    const [first] = chars;
    return (
      first !== undefined &&
      chars.map(({ char }) => char).join('') === visible.join('') &&
      reaches(along, first.along) &&
      reaches(last, chars.at(-1)?.along ?? null) &&
      near(across, first.across, SUMMED)
    );
  });
  return at === glyphs.length && starts.every(Boolean);
}

/** Whether a place along a line is where it is said to be, if that is known. */
const reaches = (seen: number | null, said: number | null): boolean =>
  seen !== null && (said === null || near(seen, said, SUMMED + DRIFT * seen));

const coincide = (seen: readonly Painted[], said: readonly Painted[]): boolean =>
  seen.length === said.length &&
  seen.every((one, i) => {
    const other = said[i] as Painted;
    return (
      one.color === other.color &&
      ([0, 1] as const).every(
        (end) =>
          reaches(one.along[end], other.along[end]) &&
          near(one.across[end], other.across[end], SUMMED),
      )
    );
  });

const predicted = (probe: BodyProbe, model: BodyModel): ReturnType<typeof bodyOf> => {
  const body = bodyOf(probe, model, faces);
  return { ...body, painted: joined(body.painted, TOUCHING) };
};
for (const [question, rivals] of Object.entries(BODY_RIVALS) as [
  BodyQuestion,
  Readonly<Record<string, Partial<BodyModel>>>,
][]) {
  bodyScores[question] = score<(typeof bodies)[number], BodyModel>(
    question,
    bodies.filter(({ probe }) => probe.asks === question),
    ({ probe }) => probe.id,
    BODY_MODEL,
    Object.fromEntries(
      Object.entries(rivals).map(([name, switched]) => [name, { ...BODY_MODEL, ...switched }]),
    ),
    ({ probe, drawn, painted, height }, model) => {
      const body = predicted(probe, model);
      return (
        (body.height === null || near(body.height, height, REPORTED)) &&
        spells(drawn, body.glyphs) &&
        coincide(painted, body.painted)
      );
    },
  );
}
const shown = args[args.indexOf('--show') + 1]?.split(',') ?? [];
if (args.includes('--show')) {
  const at = (value: number | null): string => (value === null ? '?' : value.toFixed(2));
  const boxed = ({ color, along, across }: Painted): string =>
    `${color} ${along.map(at).join('..')} by ${across.map(at).join('..')}`;
  for (const { probe, drawn, painted, height } of bodies.filter((one) =>
    shown.includes(one.probe.id),
  )) {
    const body = predicted(probe, BODY_MODEL);
    console.log(`\n${probe.id}: ${at(height)} high, predicted ${at(body.height)}`);
    console.log(
      '  read',
      drawn.map(([text, x, y, last]) => `${text} ${at(x)}..${at(last)},${at(y)}`).join(' | '),
    );
    console.log(
      '  said',
      body.glyphs.map(({ char, along, across }) => `${char} ${at(along)},${at(across)}`).join(' '),
    );
    console.log('  painted', painted.map(boxed).join(' | '));
    console.log('  said   ', body.painted.map(boxed).join(' | '));
  }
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
  const rounded = (rules: Face['rules']): Face['rules'] =>
    rules && {
      underline: {
        offset: round(rules.underline.offset, 4),
        thickness: round(rules.underline.thickness, 4),
      },
      strike: {
        offset: round(rules.strike.offset, 4),
        thickness: round(rules.strike.thickness, 4),
      },
    };
  writeFileSync(
    FIXTURE,
    fixtureJson({
      $comment:
        "T15: two lines at one a:lnSpc, in points. drop is the first baseline below the top of the text, block both lines' height; a table cell gave the same. outer is two paragraphs with space before and after in a 500 pt body, both baselines below its top. stacks are paragraphs in the theme's Arial, each text drawn with its baseline, and the block's height. bodies are paragraphs of any face in a body of that width and those attributes: each text with where its first visible character starts along its line, its baseline across the lines, from the corner they start at, and where its last one starts, and each rule or highlight as a colour, its two ends along and its two across. rules are a face's own underline and strike in ems, the top edge below the baseline. tools/ground-truth/text/line-spacing.",
      measuredOn: `PowerPoint ${session.version} build ${session.build}, Chromium ${chromium}`,
      questions: { ...questions, ...stackScores, ...bodyScores },
      faces: FACES.map((face) => ({
        face,
        ...(boxes[face] as Box),
        ...(OTHER_BOX.includes(face) ? { dividedAt: round(inPowerPoint(face) / NATURAL, 4) } : {}),
        ...(ownRules.has(face) ? { rules: rounded(ownRules.get(face)) } : {}),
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
      bodies: bodies.map(({ probe, drawn, painted, height }) => ({
        id: probe.id,
        asks: probe.asks,
        width: probe.width,
        attrs: bodyAttrs(probe).trim(),
        xml: bodyXml(probe),
        ...(probe.vert === undefined ? { height: round(height, 3) } : {}),
        drawn: drawn.map(([text, ...at]) => [text, ...at.map((value) => round(value, 2))]),
        ...(painted.length === 0
          ? {}
          : {
              painted: painted.map(({ color, along, across }) => [
                color,
                ...[...along, ...across].map((value) => round(value ?? NaN, 2)),
              ]),
            }),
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
