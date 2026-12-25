/**
 * The readings T15's probes are scored against: each rule, its rivals, and what either predicts.
 *
 * Lengths are points in a probe's own body, and multiples of the size in a two-line reading.
 */

import {
  HEIGHT,
  NATURAL,
  OUTER_SIZE,
  type BodyMark,
  type BodyMarker,
  type BodyPara,
  type BodyProbe,
  type BodyQuestion,
  type BodyRun,
  type Box,
  type OuterProbe,
  type Spacing,
  type StackProbe,
  type StackQuestion,
  type Tag,
} from './probes.ts';

/* -------------------------------------------------------------------------- */
/* two lines                                                                  */
/* -------------------------------------------------------------------------- */

/** The last line's height for an advance and the face's natural descent. */
export type LastLine = (advance: number, descent: number) => number;

const trimmed = (cap: number, reach: (descent: number) => number): LastLine => {
  return (advance, descent) => {
    const fitted = 0.75 * advance + Math.min(descent, cap);
    // A boundary the spacing lands on exactly belongs to the whole line.
    return advance <= reach(descent) + 1e-9 ? Math.max(advance, fitted) : fitted;
  };
};

/** Three quarters of the advance and the descent, which counts for a quarter of a line at most. */
export const lastLine = trimmed(NATURAL / 4, (descent) => Math.max(NATURAL, 4 * descent));

export const LAST_LINE_RIVALS: Readonly<Record<string, LastLine>> = {
  'the whole advance': (advance) => advance,
  'the whole descent': trimmed(Infinity, (descent) => Math.max(NATURAL, 4 * descent)),
  'whole up to single spacing only': trimmed(NATURAL / 4, () => NATURAL),
  "Arial's numbers for every face": (advance) =>
    trimmed(NATURAL / 4, () => NATURAL)(advance, 0.227618991),
};

/** The baseline's depth below the top of its line, given the last line's height. */
export type Baseline = (advance: number, descent: number, last: number, box: Box) => number;

export const baseline: Baseline = (_, descent, last) => last - descent;

export const BASELINE_RIVALS: Readonly<Record<string, Baseline>> = {
  "the face's share of the advance": (advance, descent) => advance * (1 - descent / NATURAL),
  'the natural descent above the next line': (advance, descent) => advance - descent,
  'three quarters down': (advance) => 0.75 * advance,
  'CSS half-leading': (advance, _, __, box) =>
    (advance - box.ascent - box.descent) / 2 + box.ascent,
};

/** What the outer spacing adds: above the first line, below the last, and to the block's height. */
export type Outer = (probe: OuterProbe) => { above: number; height: number; whole: boolean };

export const outer: Outer = ({ kept, before, after }) =>
  kept
    ? { above: before, height: before + after, whole: true }
    : { above: 0, height: 0, whole: false };

export const OUTER_RIVALS: Readonly<Record<string, Outer>> = {
  'the flag ignored': () => ({ above: 0, height: 0, whole: false }),
  'counted in the height alone': ({ kept, before, after }) => ({
    above: 0,
    height: kept ? before + after : 0,
    whole: kept,
  }),
  'the last line still trimmed': (probe) => ({ ...outer(probe), whole: false }),
};

const NO_BOX: Box = { ascent: 0, descent: 0 };

/** The two baselines below the top of the body, in points, under a reading of the outer spacing. */
export function outerBaselines(probe: OuterProbe, rule: Outer, descent: number): [number, number] {
  const advance = (probe.pct / 100) * NATURAL;
  const last = lastLine(advance, descent);
  const { above, height, whole } = rule(probe);
  const pitch = advance * OUTER_SIZE + probe.before + probe.after;
  const block = pitch + (whole ? advance : last) * OUTER_SIZE + height;
  const start = { t: 0, ctr: (HEIGHT - block) / 2, b: HEIGHT - block }[probe.anchor];
  const first = start + above + baseline(advance, descent, last, NO_BOX) * OUTER_SIZE;
  return [first, first + pitch];
}

/* -------------------------------------------------------------------------- */
/* stacks                                                                     */
/* -------------------------------------------------------------------------- */

/** One answer to each question about a stack; a run with no character is no run. */
export interface StackRules {
  /** What sizes a line with nothing on it but the break that ends it. */
  readonly empty: 'its break' | 'the break before' | 'the line before';
  /** What sizes the empty line a paragraph ends on. */
  readonly trailing: 'the mark, else the break' | 'the break' | 'the mark alone';
  /** What sizes an empty paragraph with no mark of its own. */
  readonly unstated:
    'the mark before it' | 'nothing' | 'the first run before it' | 'the last run before it';
  /** Whose natural line a percentage of space is a percentage of. */
  readonly space: 'the line it touches' | 'the largest line' | 'the first line';
  /** Whether an empty paragraph has its space before and after. */
  readonly paid: 'yes' | 'no';
  /** Which paragraphs draw their marker. */
  readonly marker:
    'any with a character or a break' | 'every one' | 'any with text' | 'any with a run or a break';
  /** Whether an empty paragraph takes a number. */
  readonly counted: 'no' | 'yes';
}

export const STACK_WINNERS: StackRules = {
  empty: 'its break',
  trailing: 'the mark, else the break',
  unstated: 'the mark before it',
  space: 'the line it touches',
  paid: 'yes',
  marker: 'any with a character or a break',
  counted: 'no',
};

export const STACK_RIVALS: { readonly [Q in StackQuestion]: readonly StackRules[Q][] } = {
  empty: ['the break before', 'the line before'],
  trailing: ['the break', 'the mark alone'],
  unstated: ['nothing', 'the first run before it', 'the last run before it'],
  space: ['the largest line', 'the first line'],
  paid: ['no'],
  marker: ['every one', 'any with text', 'any with a run or a break'],
  counted: ['yes'],
};

/** Whatever size nothing states. */
const UNSTATED = 18;

/** Each text a stack draws, markers included, with its baseline from the top; and the height. */
export function stackOf(
  { paras }: StackProbe,
  rules: StackRules,
  descent: number,
): { lines: [text: string, baseline: number][]; height: number } {
  const lines: [string, number][] = [];
  let at = 0;
  let number = 0;
  let inherited = UNSTATED;
  paras.forEach((para, index) => {
    const items = para.items.filter((item) => 'br' in item || item[0] !== '');
    const breaks = items.filter((item) => 'br' in item).map((item) => item.br ?? UNSTATED);
    const unstated = items.length === 0 ? inherited : UNSTATED;
    const mark = {
      'the mark, else the break': para.end ?? breaks.at(-1) ?? unstated,
      'the break': breaks.at(-1) ?? para.end ?? unstated,
      'the mark alone': para.end ?? unstated,
    }[rules.trailing];
    const sizeOf = (item: (typeof items)[number] | undefined): number | undefined =>
      item === undefined ? undefined : 'br' in item ? (item.br ?? UNSTATED) : item[1];
    inherited = {
      'the mark before it': para.end ?? sizeOf(items.at(-1)) ?? inherited,
      nothing: UNSTATED,
      'the first run before it': sizeOf(items[0]) ?? inherited,
      'the last run before it': para.end ?? sizeOf(para.items.at(-1)) ?? inherited,
    }[rules.unstated];
    const rows: { text: string; size: number }[] = [{ text: '', size: 0 }];
    for (const item of items) {
      const row = rows.at(-1) as (typeof rows)[number];
      if ('br' in item) rows.push({ text: '', size: 0 });
      else rows[rows.length - 1] = { text: row.text + item[0], size: Math.max(row.size, item[1]) };
    }
    rows.forEach((row, i) => {
      if (row.size > 0) return;
      const own = i === breaks.length ? mark : (breaks[i] ?? mark);
      const earlier = i === 0 ? undefined : { break: breaks[i - 1], line: rows[i - 1]?.size };
      rows[i] = {
        text: '',
        size:
          i === breaks.length || rules.empty === 'its break'
            ? own
            : ((rules.empty === 'the break before' ? earlier?.break : earlier?.line) ?? own),
      };
    });
    const sizes = rows.map((row) => row.size);
    const spaceOf = (spacing: Spacing | undefined, touching: number | undefined): number => {
      if (spacing === undefined || (items.length === 0 && rules.paid === 'no')) return 0;
      if ('pts' in spacing) return spacing.pts;
      const size = {
        'the line it touches': touching,
        'the largest line': Math.max(...sizes),
        'the first line': sizes[0],
      }[rules.space];
      return (spacing.pct / 100) * NATURAL * (size ?? 0);
    };
    if (index > 0) at += spaceOf(para.before, sizes[0]);
    const drawsMarker = {
      'any with a character or a break': items.length > 0,
      'every one': true,
      'any with text': rows.some((row) => row.text !== ''),
      'any with a run or a break': para.items.length > 0,
    }[rules.marker];
    if (para.marker === 'number' && (items.length > 0 || rules.counted === 'yes')) number += 1;
    rows.forEach((row, i) => {
      const y = at + baseline(NATURAL, descent, lastLine(NATURAL, descent), NO_BOX) * row.size;
      if (i === 0 && para.marker !== undefined && drawsMarker) {
        lines.push([para.marker === 'bullet' ? '•' : `${String(number)}.`, y]);
      }
      if (row.text.trim() !== '') lines.push([row.text, y]);
      at += NATURAL * row.size;
    });
    if (index < paras.length - 1) at += spaceOf(para.after, sizes.at(-1));
  });
  return { lines, height: at };
}

/* -------------------------------------------------------------------------- */
/* whole bodies                                                               */
/* -------------------------------------------------------------------------- */

/** The size a line's closing mark counts at. */
type MarkSize =
  | 'the run before it, by its own shift'
  | 'the run before it, unshifted'
  | 'the run before it, as drawn'
  | 'its own'
  | "the line's"
  | 'none';

/** How a body is set: one switch for each thing a rival reads another way. */
export interface BodyModel {
  /** What a paragraph's first line is wrapped in, of the column. */
  readonly firstWidth: 'past its start' | 'past marL' | 'whole';
  /** Whether a line after a break is indented as the first is. */
  readonly breakIndents: boolean;
  /** Whether a marker moves with a line that is centred or set right. */
  readonly markerTravels: boolean;
  readonly marRNarrows: boolean;

  /** The size a line's natural height follows: its characters' as drawn, or as asked for. */
  readonly sizedBy: 'drawn' | 'asked';
  /** Whether a shift shrinks small capitals again. */
  readonly shrunkTwice: boolean;
  /** Whether a space hanging at the end of a line counts in its size. */
  readonly hangingSized: boolean;
  readonly markInHeight: MarkSize;

  /** Whose boxes divide a line into what is above its baseline and below. */
  readonly dividedBy: 'every run as drawn' | 'every run as asked' | 'the largest run';
  readonly markInSplit: MarkSize;
  readonly markOnEveryLine: boolean;
  readonly markerInSplit: boolean;
  /** Whether a box is first scaled to the natural line. */
  readonly boxesScaled: boolean;

  /** Where glyphs sit across a line of an East Asian column. */
  readonly turnedAbout: 'half a natural line' | 'half the advance' | 'its baseline';
  readonly markerTurned: 'as text is' | 'on the baseline beside it';
  readonly centredAt: 'drawn' | 'asked';
  /** Which way a shift moves an upright glyph: across its line, as any other, or along it. */
  readonly uprightRise: 'across' | 'along';
  /** Where sideways text after an upright glyph starts. */
  readonly sidewaysFrom: 'its place' | 'the start of the line';

  /** Whether line spacing widens a stacked column. */
  readonly columnSpaced: boolean;
  readonly emptyColumn: boolean;
  /** Whether a stacked column breaks as a line does, by words and with its closing spaces hanging. */
  readonly columnBreaksByWord: boolean;
  /** Whether a paragraph's space before and after trade sides where lines stack from the left. */
  readonly spaceSwaps: boolean;

  /** Which tags hold a mark to the line it closes: what may not start or end one, and what hangs. */
  readonly held: 'Japanese or Chinese, either tag' | 'the first tag' | 'Korean too' | 'any';
  /** Whose tag that is. */
  readonly heldBy: 'the mark' | 'its neighbour';
  /** Whether a mark is held even with spaces between it and the end of the line. */
  readonly heldPastSpace: boolean;
  /** Whether a run that leaves a tag out has its paragraph's. */
  readonly tagsInherited: boolean;

  /** Whether a mark at the end of a line counts when the line is centred or set right. */
  readonly markAligned: 'counted' | 'aside' | 'aside where it hangs';
  /** Which overfull lines start no further left than their column. */
  readonly keptIn: 'every wrapped one' | 'those set right' | 'unwrapped too' | 'none';

  /** Which bodies are centred as one, between the edges of all their lines. */
  readonly blockCentred: 'anchored so or all centred' | 'anchored so' | 'none';
  /** What those edges are. */
  readonly blockEdges: 'the lines and their margins' | 'the lines' | 'the column and the lines';
  /** Whether closing spaces count, and spare room is shared, in text that does not wrap. */
  readonly unwrappedSpaces: 'counted' | 'counted in the block' | 'aside';
  readonly unwrappedStretched: boolean;

  readonly hyphenDrawn: 'where a line wraps' | 'at every end' | 'never';
  readonly hyphenAligned: boolean;

  /** Which spaces take up a justified line's spare room. */
  readonly stretched: 'between its words' | 'every one' | 'none';
  /** Whether a no-break space does as well. */
  readonly noBreakStretched: boolean;
  /** Which characters take it up as a space does, and on which side of a gap. */
  readonly spread: 'East Asian, the first tag' | 'either tag' | 'ideographs' | 'none';
  readonly spreadBeside: 'either side' | 'before it' | 'both sides';
  /** What takes up a distributed line's: every gap, every character's far side, or its spaces. */
  readonly distributed: 'gaps' | 'characters' | 'spaces';
  /** Where a stretched line with no gap to widen goes. */
  readonly alone:
    | 'the middle, or the start if it wraps'
    | 'the middle'
    | 'the middle if distributed'
    | 'the start';

  /** Whether the letters of a run that needs shaping are spread, and its spaces under `justLow`. */
  readonly shapedSpread: boolean;
  readonly shapedLow: boolean;
  /** Whether a gap beside a character past the basic plane is widened. */
  readonly astralSpread: boolean;
  /** What `thaiDist` spreads besides spaces. */
  readonly thaiSpread: 'Thai tagged Thai' | 'anything tagged Thai' | 'nothing';

  /** What neighbours underlined alike have: one rule at their mean by width, or one each. */
  readonly underlines: 'by width' | 'evenly' | "the first's" | "the largest's" | 'one each';
  /** The same in a turned line, where the rule of the deepest baseline is the rule of all. */
  readonly turnedUnderlines: "the deepest's" | "the first's" | "the widest's" | 'by width';
  /** Whether a superscript moves the rule it shares with level text, and a subscript shares one. */
  readonly shiftedUnderlines: boolean;
  readonly subscriptsShare: boolean;
  /** Whether a run's closing spaces count in its share of a rule. */
  readonly closingWeighed: 'unless stretched' | 'always' | 'never';
  /** Whether a run that is only closing spaces has a share. */
  readonly closingRunWeighed: boolean;
  /** The size small capitals are ruled at. */
  readonly capsRuledAt: 'asked' | 'drawn';
  /** Where a rule stops: at the line's last character, each run's, or each word's. */
  readonly ruledTo: 'the line' | 'the run' | 'the word';
  /** Whose rule has one place: every underlined neighbour's, or that of those alike. */
  readonly ruledTogether: 'every neighbour' | 'those alike';
  /** What an underline stays within: its run's own natural line, all of its line's, or nothing. */
  readonly ruledWithin: "its run's own line" | 'the line' | 'nothing';

  /** Whose underline a stacked column's neighbours have, the leftmost glyph's being the deepest. */
  readonly columnUnderline: "the deepest's" | "the first's" | "the widest's" | 'by width';
  /** Whether a superscript has a say there beside level text. */
  readonly columnShifted: boolean;
  /** What an underline of stacked glyphs is measured from. */
  readonly columnRuledFrom: 'the glyph' | 'the middle' | 'the cell';
  /** Whether a strike crosses each stacked glyph, at the size it is drawn or asked for. */
  readonly columnStruck: 'across, as drawn' | 'across, as asked' | 'down the column';
  readonly columnSpacesStruck: boolean;

  /** What a highlight covers from top to bottom. */
  readonly litBy:
    | 'every box on the line'
    | 'the tallest box'
    | "the line's own height"
    | "its run's box about its baseline"
    | "the line's descent and the tallest box";
  readonly markLit: boolean;
  readonly markerLit: boolean;
  /** Which closing spaces are lit: those a line wraps at, those that end a paragraph or a row. */
  readonly spacesLit: 'wrapped' | 'every one' | 'none';
  /** How wide the highlight of a stacked column is. */
  readonly columnLitBy:
    | 'its cells about their glyphs'
    | 'its widest cell'
    | "each run's own cell"
    | "its widest cell and half its widths' spread"
    | 'its cells about the glyphs lit';
}

export const BODY_MODEL: BodyModel = {
  firstWidth: 'past its start',
  breakIndents: false,
  markerTravels: true,
  marRNarrows: true,
  sizedBy: 'drawn',
  shrunkTwice: false,
  hangingSized: true,
  markInHeight: 'the run before it, by its own shift',
  dividedBy: 'every run as drawn',
  markInSplit: 'the run before it, by its own shift',
  markOnEveryLine: false,
  markerInSplit: false,
  boxesScaled: true,
  turnedAbout: 'half a natural line',
  markerTurned: 'as text is',
  centredAt: 'drawn',
  uprightRise: 'across',
  sidewaysFrom: 'its place',
  columnSpaced: true,
  emptyColumn: true,
  columnBreaksByWord: true,
  spaceSwaps: true,
  held: 'Japanese or Chinese, either tag',
  heldBy: 'the mark',
  heldPastSpace: true,
  tagsInherited: true,
  markAligned: 'counted',
  keptIn: 'every wrapped one',
  blockCentred: 'anchored so or all centred',
  blockEdges: 'the lines and their margins',
  unwrappedSpaces: 'counted',
  unwrappedStretched: false,
  hyphenDrawn: 'where a line wraps',
  hyphenAligned: true,
  stretched: 'between its words',
  noBreakStretched: true,
  spread: 'East Asian, the first tag',
  spreadBeside: 'either side',
  distributed: 'gaps',
  alone: 'the middle, or the start if it wraps',
  shapedSpread: false,
  shapedLow: false,
  astralSpread: false,
  thaiSpread: 'Thai tagged Thai',
  underlines: 'by width',
  turnedUnderlines: "the deepest's",
  shiftedUnderlines: false,
  subscriptsShare: false,
  closingWeighed: 'unless stretched',
  closingRunWeighed: false,
  capsRuledAt: 'asked',
  ruledTo: 'the line',
  ruledTogether: 'every neighbour',
  ruledWithin: "its run's own line",
  columnUnderline: "the deepest's",
  columnShifted: true,
  columnRuledFrom: 'the glyph',
  columnStruck: 'across, as drawn',
  columnSpacesStruck: false,
  litBy: 'every box on the line',
  markLit: true,
  markerLit: false,
  spacesLit: 'wrapped',
  columnLitBy: 'its cells about their glyphs',
};

/** Each question's rivals: what each reads otherwise than `BODY_MODEL`. */
export const BODY_RIVALS: Readonly<
  Record<BodyQuestion, Readonly<Record<string, Partial<BodyModel>>>>
> = {
  width: {
    'the column past marL': { firstWidth: 'past marL' },
    'the whole column': { firstWidth: 'whole' },
    'indented after a break too': { breakIndents: true },
  },
  travel: { nowhere: { markerTravels: false } },
  right: { nothing: { marRNarrows: false } },
  sized: {
    'the largest size asked for': { sizedBy: 'asked', markInHeight: 'none' },
    'the largest as drawn, the mark aside': { markInHeight: 'none' },
    'the largest as drawn, the mark at its own size': { markInHeight: 'its own' },
    'the largest as drawn, the mark unshifted': { markInHeight: 'the run before it, unshifted' },
    'small capitals shrunk again by a shift': { shrunkTwice: true },
    'the largest as drawn, a hanging space aside': { hangingSized: false },
  },
  shared: {
    'every run at its drawn size': { markInSplit: 'none' },
    'every run at its asked size, and the mark': { dividedBy: 'every run as asked' },
    'every run at its drawn size, and the mark at its own': { markInSplit: 'its own' },
    "every run at its drawn size, and the mark at the line's": { markInSplit: "the line's" },
    "every run at its drawn size, and the mark at that run's drawn size": {
      markInSplit: 'the run before it, as drawn',
    },
    'every run at its drawn size, and the mark unshifted': {
      markInSplit: 'the run before it, unshifted',
    },
    'every run at its drawn size, and the mark on every line': { markOnEveryLine: true },
    'every run at its drawn size, and the mark and the marker': { markerInSplit: true },
    'the largest run': { dividedBy: 'the largest run' },
    'the boxes unscaled': { boxesScaled: false },
  },
  turned: {
    'centred on half a line, a marker on the baseline beside it': {
      markerTurned: 'on the baseline beside it',
    },
    'centred on half the advance': { turnedAbout: 'half the advance' },
    "on the face's baseline": { turnedAbout: 'its baseline' },
    'centred at the size asked for': { centredAt: 'asked' },
    'an upright glyph raised along its line': { uprightRise: 'along' },
    'sideways text from the start of its line': { sidewaysFrom: 'the start of the line' },
  },
  column: {
    'its cell': { columnSpaced: false },
    'its cell, or nothing if empty': { emptyColumn: false },
    'its cell at the size asked for': { sizedBy: 'asked', markInHeight: 'none' },
    'its cell, the mark aside': { markInHeight: 'none' },
    'its cell, the mark at its own size': { markInHeight: 'its own' },
  },
  stacked: { 'as many cells as fit': { columnBreaksByWord: false } },
  mirrored: { 'before first, after last': { spaceSwaps: false } },
  tagged: {
    'a mark held in any language': { held: 'any' },
    'a mark held by the first tag': { held: 'the first tag' },
    'a mark held in Korean too': { held: 'Korean too' },
    "a mark held by its neighbour's tag": { heldBy: 'its neighbour' },
    'a mark held only where no space parts it from the break': { heldPastSpace: false },
    "each run's own tags alone": { tagsInherited: false },
    'characters spread by either tag': { spread: 'either tag' },
    'ideographs spread in any language': { spread: 'ideographs' },
    'no character spread': { spread: 'none' },
  },
  aligned: {
    'the mark aside': { markAligned: 'aside' },
    'the mark aside where it hangs': { markAligned: 'aside where it hangs' },
    'the line past the start of its column': { keptIn: 'none' },
    'the line past it unless set right': { keptIn: 'those set right' },
    'a centred body starting where its column does': { blockCentred: 'anchored so' },
  },
  centred: {
    'every line by itself': { blockCentred: 'none', keptIn: 'none' },
    'the block as wide as its furthest line': { blockEdges: 'the column and the lines' },
    'the block, its margins aside': { blockEdges: 'the lines' },
    'the block only where anchored so': { blockCentred: 'anchored so' },
    'unwrapped lines kept in their column': { keptIn: 'unwrapped too' },
    'closing spaces never counted': { unwrappedSpaces: 'aside' },
    'closing spaces counted in the block alone': { unwrappedSpaces: 'counted in the block' },
    'unwrapped lines justified': { unwrappedStretched: true },
  },
  hyphened: {
    'no hyphen': { hyphenDrawn: 'never' },
    'a hyphen at every end': { hyphenDrawn: 'at every end' },
    'a hyphen no alignment counts': { hyphenAligned: false },
  },
  stretched: {
    'every space on the line': { stretched: 'every one' },
    nothing: { stretched: 'none', distributed: 'spaces' },
    'a no-break space kept as it is': { noBreakStretched: false },
    'the spaces alone, whatever the tag': { spread: 'none' },
    'ideographs, whatever the tag': { spread: 'ideographs' },
    'the gap after a tagged character alone': { spreadBeside: 'before it' },
    'the gap between two tagged characters alone': { spreadBeside: 'both sides' },
    'the spaces, distributed or not': { distributed: 'spaces' },
    "every character's far side": { distributed: 'characters' },
    'a lone word left at the start': { alone: 'the start' },
    'a lone word centred if distributed alone': { alone: 'the middle if distributed' },
    'a lone word centred where it wraps too': { alone: 'the middle' },
    'a gap beside a character past the basic plane too': { astralSpread: true },
    'any letter tagged Thai under thaiDist': { thaiSpread: 'anything tagged Thai' },
  },
  shaped: {
    'shaped letters as any others': { shapedSpread: true },
    'the spaces of a shaped run under justLow too': { shapedLow: true },
    'no letter under thaiDist': { thaiSpread: 'nothing' },
  },
  ruled: {
    'one rule a run': { underlines: 'one each' },
    'one rule a run, its closing spaces aside': { underlines: 'one each', ruledTo: 'the run' },
    'one rule a word': { ruledTo: 'the word' },
    'the mean of the runs, evenly': { underlines: 'evenly' },
    "the first run's": { underlines: "the first's" },
    "the largest run's": { underlines: "the largest's" },
    'superscripts counted beside level text': { shiftedUnderlines: true },
    'subscripts sharing too': { subscriptsShare: true },
    'closing spaces weighed however the line is set': { closingWeighed: 'always' },
    'closing spaces never weighed': { closingWeighed: 'never' },
    'a run of closing spaces weighed too': { closingRunWeighed: true },
    'small capitals at the size drawn': { capsRuledAt: 'drawn' },
    'the mean of those alike in colour and kind': { ruledTogether: 'those alike' },
    'the mean in a turned line too': { turnedUnderlines: 'by width' },
    "the first run's in a turned line": { turnedUnderlines: "the first's" },
    "the widest run's in a turned line": { turnedUnderlines: "the widest's" },
    'wherever its face puts it': { ruledWithin: 'nothing' },
    'kept in the whole line, once shared': { ruledWithin: 'the line' },
  },
  lit: {
    "the line's own height": { litBy: "the line's own height" },
    "each run's own box about its baseline": { litBy: "its run's box about its baseline" },
    'the tallest box on the line': { litBy: 'the tallest box' },
    "the tallest box, down to the line's descent": {
      litBy: "the line's descent and the tallest box",
    },
    'every box but the mark': { markLit: false },
    'every box and the marker': { markerLit: true },
    'every closing space': { spacesLit: 'every one' },
    'no closing space': { spacesLit: 'none' },
  },
  columnRuled: {
    "the first run's": { columnUnderline: "the first's" },
    "the widest run's": { columnUnderline: "the widest's" },
    'the mean of the runs': { columnUnderline: 'by width' },
    "each colour's and kind's own": { ruledTogether: 'those alike' },
    'one rule a run': { underlines: 'one each' },
    'superscripts aside beside level text': { columnShifted: false },
    'subscripts sharing too': { subscriptsShare: true },
    'small capitals at the size drawn': { capsRuledAt: 'drawn' },
    'wherever its face puts it': { ruledWithin: 'nothing' },
    'kept in the whole column, once shared': { ruledWithin: 'the line' },
    'measured from the middle of the column': { columnRuledFrom: 'the middle' },
    'measured from its cell': { columnRuledFrom: 'the cell' },
    'one rule a word': { ruledTo: 'the word' },
    'struck down the column': { columnStruck: 'down the column' },
    'struck at the size asked for': { columnStruck: 'across, as asked' },
    'spaces struck too': { columnSpacesStruck: true },
  },
  columnLit: {
    'its widest cell': { columnLitBy: 'its widest cell' },
    "each run's own cell": { columnLitBy: "each run's own cell" },
    "its widest cell and half its widths' spread": {
      columnLitBy: "its widest cell and half its widths' spread",
    },
    'its cells about the glyphs lit': { columnLitBy: 'its cells about the glyphs lit' },
    'its cells about their glyphs, the mark aside': { markLit: false },
    'every closing space': { spacesLit: 'every one' },
    'no closing space': { spacesLit: 'none' },
  },
};

/** Where one rule of a face lies: its top edge below the baseline, and how thick it is, in ems. */
export interface FaceRule {
  readonly offset: number;
  readonly thickness: number;
}

/** What a prediction needs to know of a face. */
export interface Face {
  readonly box: Box;
  /** Its underline and its strike, for the faces the probes rule. */
  readonly rules?: { readonly underline: FaceRule; readonly strike: FaceRule } | undefined;
}

/** One character: where it starts along its line, if its face's advances are known, and across. */
export interface Glyph {
  readonly char: string;
  readonly along: number | null;
  readonly across: number;
}

/** A painted box in a body's own axes, the lines' then the stack's. */
export interface Painted {
  readonly color: string;
  /** Null past a character whose advance is not known. */
  readonly along: readonly [number | null, number | null];
  readonly across: readonly [number, number];
}

/** Boxes in the order they are read, those of one colour that touch or overlap on a line joined. */
export function joined(boxes: readonly Painted[], within: number): readonly Painted[] {
  const near = (a: number, b: number): boolean => Math.abs(a - b) <= within;
  const follows = (end: number | null, start: number | null): boolean =>
    end === null || start === null || start <= end + within;
  const out: Painted[] = [];
  const sorted = [...boxes].sort((a, b) =>
    near(a.across[0], b.across[0])
      ? (a.along[0] ?? Infinity) - (b.along[0] ?? Infinity)
      : a.across[0] - b.across[0],
  );
  for (const box of sorted) {
    const last = out.at(-1);
    if (
      last?.color === box.color &&
      follows(last.along[1], box.along[0]) &&
      near(last.across[0], box.across[0]) &&
      near(last.across[1], box.across[1])
    ) {
      out[out.length - 1] = { ...last, along: [last.along[0], box.along[1]] };
    } else out.push(box);
  }
  return out;
}

/** Advances in font units of the letters the probes place one by one. */
const ARIAL: Readonly<Record<string, number>> = {
  ' ': 569,
  a: 1139,
  b: 1139,
  c: 1024,
  d: 1139,
  A: 1366,
  B: 1366,
  C: 1479,
  D: 1479,
  E: 1366,
  W: 1933,
  i: 455,
  '@': 2079,
  '-': 682,
  '•': 717,
};
const SNAP: Readonly<Record<string, number>> = { a: 1292, b: 1284 };
const TAHOMA: Readonly<Record<string, number>> = {
  ' ': 640,
  a: 1075,
  b: 1132,
  '1': 1118,
  '2': 1118,
  '.': 620,
  ก: 1219,
  ข: 1255,
  ง: 1008,
};

/** A character's advance in ems, or null in a face whose advances no probe needs. */
function advanceIn(face: string, char: string): number | null {
  if (isCombining(char)) return 0;
  if (face === 'Courier New') return 1229 / 2048;
  if (face === 'MS Gothic') return isUpright(char) ? 1 : 0.5;
  const units = { Arial: ARIAL, 'Snap ITC': SNAP, Tahoma: TAHOMA }[face]?.[char];
  return units === undefined ? null : units / 2048;
}

/** Whether a character is drawn on the one before it. */
const isCombining = (char: string): boolean => /^\p{M}$/u.test(char);
/** Whether a run holds a character that is shaped with its neighbours. */
const isShaped = ({ text }: BodyRun): boolean => /[\p{M}\p{Script=Thai}]/u.test(text);
const isAstral = ({ char }: Char): boolean => (char.codePointAt(0) ?? 0) > 0xffff;

/** Whether a character stands upright in a turned line. */
const isUpright = (char: string): boolean => (char.codePointAt(0) ?? 0) > 0x2e80;

/** Seven sixths of the font's box, the cell of a stacked glyph (T6). */
const CELL = 7 / 6;

/** A face at a size: one part of what sizes, divides or lights a line. */
interface Part {
  readonly face: string;
  readonly size: number;
}

/** One character as it is drawn. */
interface Char extends Part {
  readonly char: string;
  readonly run: BodyRun;
  /** How far it moves the pen; null where no probe asks, which only an unwrapped line may hold. */
  readonly advance: number | null;
  /** Whether a soft hyphen follows it, and whether it is the hyphen one is drawn as. */
  readonly soft?: boolean;
  readonly added?: boolean;
}

/** One line of a paragraph, before it has a height. */
interface Line {
  readonly chars: readonly Char[];
  /** How many characters come before the spaces it closes with, and whether the last hangs. */
  readonly seen: number;
  readonly hangs: boolean;
  /** The break or the paragraph mark that closes it, where one does. */
  readonly mark: BodyMark | undefined;
  /** The last character of its row, whose run sizes the mark. */
  readonly before: Char | undefined;
  readonly marker: { readonly run: BodyRun; readonly at: number } | undefined;
  /** Where it starts in the column, and what is left of the column there. */
  readonly left: number;
  readonly room: number;
  /** Whether it ends its row, and its paragraph. */
  readonly closing: boolean;
  readonly last: boolean;
}

/** A line with everything on it placed, from its own top and the start of its column. */
interface SetLine extends Line {
  readonly height: number;
  /** Its baseline, or its middle where glyphs are centred. */
  readonly drop: number;
  /** What it has below that at single spacing. */
  readonly descent: number;
  /** Where each character starts, and where the last one ends; null past an unknown advance. */
  readonly starts: readonly (number | null)[];
  /** How far alignment moved it, and whether its spare room was shared out instead. */
  readonly offset: number;
  readonly justified: boolean;
  /** Its edges along the body, its paragraph's margins included or not. */
  readonly edges: readonly [number, number];
}

/** What every step of setting a body needs: the model, the faces, and which way its lines run. */
interface Setting {
  readonly model: BodyModel;
  readonly faces: Readonly<Record<string, Face>>;
  readonly stacked: boolean;
  readonly turned: boolean;
  /** Whether lines stack from the left, where the quarter turn sends the first right. */
  readonly mirrored: boolean;
  /** The length of a line, before any margin. */
  readonly column: number;
  readonly unwrapped: boolean;
}

const isShifted = (run: { readonly shift?: number }): boolean => run.shift !== undefined;
const isSpace = ({ char }: Char): boolean => char === ' ';
const isBlank = ({ char }: Char): boolean => char.trim() === '';
const widthOf = (chars: readonly Char[]): number =>
  chars.reduce((sum, { advance }) => sum + (advance ?? 0), 0);

/** Marks the probes wrap at: some may not start a line, one may not end it, and some hang. */
const NO_START = '。、ー.,';
const NO_END = '「';
const HANGING = '。、.,';

const ENGLISH: Tag = { lang: 'en-US' };
const isIn = (languages: RegExp, ...tags: readonly (string | undefined)[]): boolean =>
  tags.some((tag) => tag !== undefined && languages.test(tag));

/** Whether a character's tag holds a mark to its line. */
function holds({ model }: Setting, { run: { tag = ENGLISH } }: Char): boolean {
  const { lang, altLang } = tag;
  return {
    'Japanese or Chinese, either tag': isIn(/^(ja|zh)\b/, lang, altLang),
    'the first tag': isIn(/^(ja|zh)\b/, lang),
    'Korean too': isIn(/^(ja|zh|ko)\b/, lang, altLang),
    any: true,
  }[model.held];
}

/** Whether a character takes a share of a justified line's spare room, as a space does. */
function spreads({ model }: Setting, { char, run: { tag = ENGLISH } }: Char): boolean {
  const { lang, altLang } = tag;
  return {
    'East Asian, the first tag': isIn(/^(ja|zh|ko)\b/, lang),
    'either tag': isIn(/^(ja|zh|ko)\b/, lang, altLang),
    ideographs: isUpright(char),
    none: false,
  }[model.spread];
}
const riseOf = ({ run }: Char): number => ((run.shift ?? 0) / 100000) * run.size;
const largestOf = (values: readonly number[]): number => Math.max(...values);

const faceBox = ({ faces }: Setting, face: string): Box => (faces[face] as Face).box;
const boxOf = (setting: Setting, { face, size }: Part): number => {
  const { ascent, descent } = faceBox(setting, face);
  return (ascent + descent) * size;
};
const shareOf = (setting: Setting, face: string): number =>
  faceBox(setting, face).descent / boxOf(setting, { face, size: 1 });
const isCentred = ({ stacked, turned, model }: Setting): boolean =>
  stacked || (turned && model.turnedAbout !== 'its baseline');
/** How far below the middle of a turned line a face's own baseline lies. */
const sinkOf = (setting: Setting, { face, size }: Part): number => {
  const { ascent, descent } = faceBox(setting, face);
  return setting.turned && isCentred(setting) ? ((ascent - descent) / 2) * size : 0;
};

/** How wide a character is drawn, which a stacked one's cell is not. */
const glyphWidth = ({ face, char, size }: Part & { readonly char: string }): number =>
  (advanceIn(face, char) ?? 0) * size;

const SOFT_HYPHEN = String.fromCharCode(0xad);

function charsOf(
  setting: Setting,
  runs: readonly BodyRun[],
  { inherits }: BodyPara,
): readonly Char[] {
  const { model, stacked } = setting;
  const tagged = runs.map((run) => ({
    ...run,
    tag: { ...(model.tagsInherited ? inherits : {}), ...(run.tag ?? ENGLISH) },
  }));
  return tagged.flatMap((run) =>
    [...run.text].flatMap((letter, i, letters): Char[] => {
      if (letter === SOFT_HYPHEN) return [];
      const char = run.smallCaps === true ? letter.toUpperCase() : letter;
      const caps = char === letter ? 1 : 0.8;
      const shift = isShifted(run) ? 2 / 3 : 1;
      const size = run.size * (isShifted(run) && !model.shrunkTwice ? shift : shift * caps);
      const em = stacked
        ? CELL * boxOf(setting, { face: run.face, size: 1 })
        : advanceIn(run.face, char);
      const soft = letters[i + 1] === SOFT_HYPHEN;
      return [{ char, run, face: run.face, size, advance: em === null ? null : em * size, soft }];
    }),
  );
}

/** The hyphen a line draws where it breaks at a soft one, in the run before it. */
const hyphenAfter = ({ run, face, size }: Char): Char => ({
  char: '-',
  run,
  face,
  size,
  advance: (advanceIn(face, '-') ?? 0) * size,
  added: true,
});

/** How many of a line's characters come before the spaces it closes with. */
function seenOf(chars: readonly Char[]): number {
  let seen = chars.length;
  while (seen > 0 && isSpace(chars[seen - 1] as Char)) seen -= 1;
  return seen;
}

/** Whether a line may end before the character at an index. */
function opensAt(setting: Setting, chars: readonly Char[], at: number): boolean {
  const { heldBy, heldPastSpace } = setting.model;
  const [before, after] = [chars[at - 1], chars[at]] as [Char, Char];
  const spaced = isSpace(before);
  if (isSpace(after)) return false;
  if (spaced && !heldPastSpace) return true;
  if (before.char === '-' || before.soft === true) return true;
  const end = spaced ? chars[seenOf(chars.slice(0, at)) - 1] : before;
  if (end === undefined || (!isUpright(end.char) && !isUpright(after.char))) return spaced;
  const own = heldBy === 'the mark';
  return !(
    (NO_START.includes(after.char) && holds(setting, own ? after : end)) ||
    (NO_END.includes(end.char) && holds(setting, own ? end : after))
  );
}

/** The part of a line that is charged to its column: all but closing spaces and a mark that hangs. */
function chargeOf(setting: Setting, chars: readonly Char[], wraps: boolean): number {
  const seen = seenOf(chars);
  const last = chars[seen - 1];
  const hangs = last !== undefined && HANGING.includes(last.char) && holds(setting, last);
  const hyphen = wraps && last?.soft === true ? (hyphenAfter(last).advance ?? 0) : 0;
  return widthOf(chars.slice(0, hangs ? seen - 1 : seen)) + hyphen;
}

/** A row of characters as its lines: at the last place that fits, or by the character. */
function brokenBy(
  setting: Setting,
  chars: readonly Char[],
  roomOf: (line: number) => number,
): readonly Pick<Line, 'chars' | 'seen' | 'hangs'>[] {
  const { model, stacked } = setting;
  const byWord = !stacked || model.columnBreaksByWord;
  const n = chars.length;
  const out: Pick<Line, 'chars' | 'seen' | 'hangs'>[] = [];
  let from = 0;
  do {
    const room = roomOf(out.length) + 1e-6;
    let to = from;
    for (let end = from + 1; byWord && end <= n; end += 1) {
      const opens = end === n || opensAt(setting, chars, end);
      if (opens && chargeOf(setting, chars.slice(from, end), end < n) <= room) to = end;
    }
    if (to === from && n > 0) {
      to = from + 1;
      while (to < n && widthOf(chars.slice(from, to + 1)) <= room) to += 1;
      while (byWord && to < n && isSpace(chars[to] as Char)) to += 1;
    }
    const line = chars.slice(from, to);
    const last = line.at(-1);
    const drawn = { 'where a line wraps': to < n, 'at every end': true, never: false };
    const set =
      last?.soft === true && drawn[model.hyphenDrawn] ? [...line, hyphenAfter(last)] : line;
    const seen = seenOf(set);
    const end = set[seen - 1];
    out.push({
      chars: set,
      seen,
      hangs:
        end !== undefined &&
        HANGING.includes(end.char) &&
        holds(setting, end) &&
        widthOf(set.slice(0, seen)) > room,
    });
    from = to;
  } while (from < n);
  return out;
}

/** A paragraph's bullet or number as a run, where it starts, and where the text beside it does. */
function markerOf({
  marker,
  marL = 0,
  indent = 0,
  rows,
}: BodyPara): { run: BodyRun; at: number; textAt: number } | undefined {
  const first = rows[0]?.runs[0];
  if (marker === undefined || first === undefined) return undefined;
  const own: BodyMarker | undefined = typeof marker === 'object' ? marker : undefined;
  const run: BodyRun = {
    text: own?.char ?? (marker === 'bullet' ? '•' : '1000.'),
    // A number is set in its text's face, whatever `a:buFont` says.
    face: own?.face ?? (marker === 'bullet' ? 'Arial' : first.face),
    size: (first.size * (own?.percent ?? 100)) / 100,
  };
  const at = Math.max(0, marL + Math.min(0, indent));
  const width = [...run.text].reduce(
    (sum, char) => sum + (advanceIn(run.face, char) ?? 0) * run.size,
    0,
  );
  return { run, at, textAt: Math.max(marL, -indent, at + width) };
}

function linesOf(setting: Setting, para: BodyPara): readonly Line[] {
  const { model } = setting;
  const { marL = 0, indent = 0, marR = 0, rows, mark: ends } = para;
  const column = setting.column - (model.marRNarrows ? marR : 0);
  const marker = markerOf(para);
  const textAt = marker?.textAt ?? marL + indent;
  const past = { 'past its start': textAt, 'past marL': marL, whole: 0 }[model.firstWidth];
  return rows.flatMap(({ runs, br }, row) => {
    const chars = charsOf(setting, runs, para);
    const closesPara = row === rows.length - 1;
    const mark = br ?? (closesPara ? (ends ?? runs.at(-1)) : undefined);
    const isFirst = (n: number): boolean => n === 0 && (row === 0 || model.breakIndents);
    const set = brokenBy(setting, chars, (n) =>
      setting.unwrapped ? Infinity : column - (isFirst(n) ? past : marL),
    );
    return set.map((line, n): Line => {
      const closing = n === set.length - 1;
      const left = isFirst(n) ? textAt : marL;
      return {
        ...line,
        mark: closing || model.markOnEveryLine ? mark : undefined,
        before: chars.at(-1),
        marker: row === 0 && n === 0 ? marker : undefined,
        left,
        room: column - left,
        closing,
        last: closing && closesPara,
      };
    });
  });
}

/** A line's closing mark at the size one reading gives it, or nothing where it does not count. */
function markPart({ mark, before, chars }: Line, rule: MarkSize): readonly Part[] {
  if (mark === undefined) return [];
  const { face } = mark;
  const shift = isShifted(mark) ? 2 / 3 : 1;
  if (before === undefined) return [{ face, size: mark.size * shift }];
  if (rule === 'none') return [];
  const size = {
    'the run before it, by its own shift': before.run.size * shift,
    'the run before it, unshifted': before.run.size,
    'the run before it, as drawn': before.size,
    'its own': mark.size * shift,
    "the line's": largestOf(chars.map(({ run }) => run.size)) * shift,
  }[rule];
  return [{ face, size }];
}

/** The height of a line at single spacing. */
function naturalOf(setting: Setting, line: Line): number {
  const { model, stacked } = setting;
  const { chars, seen } = line;
  const counted = (model.hangingSized ? chars : chars.slice(0, seen)).map((one) => ({
    face: one.face,
    size: model.sizedBy === 'asked' ? one.run.size : one.size,
  }));
  if (stacked && chars.length === 0 && !model.emptyColumn) return 0;
  const parts = [...counted, ...markPart(line, model.markInHeight)];
  return stacked
    ? CELL * largestOf(parts.map((part) => boxOf(setting, part)))
    : NATURAL * largestOf(parts.map(({ size }) => size));
}

/** The part of a line below its baseline. */
function dividedAt(setting: Setting, line: Line): number {
  const { model } = setting;
  const { chars, marker } = line;
  const asked = chars.map(({ face, run }) => ({ face, size: run.size }));
  const largest = asked.find(({ size }) => size === largestOf(asked.map((one) => one.size)));
  const parts: readonly Part[] =
    model.dividedBy === 'the largest run' && largest !== undefined
      ? [largest]
      : [
          ...(model.dividedBy === 'every run as asked' ? asked : chars),
          ...markPart(line, model.markInSplit),
          ...(marker !== undefined && model.markerInSplit ? [marker.run] : []),
        ];
  const reach = (side: keyof Box): number =>
    largestOf(
      parts.map(({ face, size }) => {
        const box = faceBox(setting, face);
        return (box[side] / (model.boxesScaled ? box.ascent + box.descent : 1)) * size;
      }),
    );
  return reach('descent') / (reach('ascent') + reach('descent'));
}

/** Where a line's characters start, once alignment has moved it and its spare room is shared. */
function startsOf(
  setting: Setting,
  { chars, seen, hangs, left, room, closing, last }: Line,
  { align, marR = 0 }: BodyPara,
): Pick<SetLine, 'starts' | 'offset' | 'justified' | 'edges'> {
  const { model, unwrapped } = setting;
  const counts = (where: BodyModel['unwrappedSpaces'][]): boolean =>
    unwrapped && where.includes(model.unwrappedSpaces);
  const end = chars[seen - 1];
  const spareTo = (to: number): number => room - widthOf(chars.slice(0, to));
  const aside =
    (end?.added === true && !model.hyphenAligned) ||
    (end !== undefined &&
      HANGING.includes(end.char) &&
      { counted: false, aside: true, 'aside where it hangs': hangs }[model.markAligned]);
  const spare = spareTo(aside ? seen - 1 : counts(['counted']) ? chars.length : seen);
  const shared = spareTo(hangs ? seen - 1 : seen);

  const isWide = (i: number): boolean => {
    const one = chars[i] as Char;
    if (align === 'justLow' && isShaped(one.run) && !model.shapedLow) return false;
    return isSpace(one) || (isBlank(one) && model.noBreakStretched);
  };
  /** Whether two characters may be parted: neither is shaped with others or past the basic plane. */
  const isLoose = (i: number): boolean =>
    [chars[i], chars[i + 1]].every(
      (one) =>
        one === undefined ||
        ((model.shapedSpread || !isShaped(one.run)) && (model.astralSpread || !isAstral(one))),
    );
  const isThai = ({ run: { text, tag = ENGLISH } }: Char): boolean => {
    const written = /\p{Script=Thai}/u.test(text);
    const tagged = isIn(/^th\b/, tag.lang, tag.altLang);
    return {
      'Thai tagged Thai': written && tagged,
      'anything tagged Thai': tagged,
      nothing: false,
    }[model.thaiSpread];
  };
  const isStretched = (i: number): boolean => {
    const [one, next] = [chars[i] as Char, chars[i + 1]];
    if (isWide(i)) return true;
    if (align === 'thaiDist') return isThai(one);
    if (align !== 'just' || next === undefined || !isLoose(i)) return false;
    const [before, after] = [spreads(setting, one), spreads(setting, next)];
    return {
      'either side': before || after,
      'before it': before,
      'both sides': before && after,
    }[model.spreadBeside];
  };
  const takes = (i: number): boolean =>
    align === 'dist'
      ? {
          gaps: i < seen - 1 && (isWide(i) || isLoose(i)),
          characters: i < seen,
          spaces: i < seen && isStretched(i),
        }[model.distributed]
      : { 'between its words': i < seen - 1, 'every one': true, none: false }[model.stretched] &&
        isStretched(i);
  const isJustified =
    (align === 'dist' || (/just|thaiDist/.test(align ?? '') && !last)) &&
    (!unwrapped || model.unwrappedStretched);
  const taking = chars.filter((_, i) => takes(i)).length;
  const justified = isJustified && shared > 0 && taking > 0;
  const share = justified ? shared / taking : 0;

  const alone =
    isJustified &&
    model.stretched !== 'none' &&
    taking === 0 &&
    {
      'the middle, or the start if it wraps': closing,
      'the middle': true,
      'the middle if distributed': closing && align === 'dist',
      'the start': false,
    }[model.alone];
  const moved = align === 'ctr' || alone ? spare / 2 : align === 'r' ? spare : 0;
  const kept = {
    'every wrapped one': !unwrapped,
    'those set right': !unwrapped && align === 'r',
    'unwrapped too': true,
    none: false,
  }[model.keptIn];
  const offset = kept ? Math.max(0, moved) : moved;
  const starts: (number | null)[] = [left + offset];
  chars.forEach((one, i) => {
    const at = starts[i] ?? null;
    starts.push(
      at === null || one.advance === null ? null : at + one.advance + (takes(i) ? share : 0),
    );
  });
  const reach = counts(['counted', 'counted in the block']) ? chars.length : seen;
  const [from, to] = [starts[0] ?? 0, starts[reach] ?? 0];
  const edges = {
    'the lines and their margins': [from - left, to + marR],
    'the lines': [from, to],
    'the column and the lines': [0, to],
  } as const;
  return { starts, offset, justified, edges: edges[model.blockEdges] };
}

function setLine(setting: Setting, line: Line, para: BodyPara): SetLine {
  const { pct = 100 } = para;
  const { model, stacked, turned } = setting;
  const natural = naturalOf(setting, line);
  const height = !stacked || model.columnSpaced ? (pct / 100) * natural : natural;
  const descent = natural * (isCentred(setting) ? 1 / 2 : dividedAt(setting, line));
  const halved = turned && model.turnedAbout === 'half the advance';
  return {
    ...line,
    ...startsOf(setting, line, para),
    height,
    descent,
    drop: halved ? height / 2 : trimmedHeight(natural, height, descent) - descent,
  };
}

/** The rule of `lastLine`, over a line's own natural height. */
function trimmedHeight(natural: number, height: number, descent: number): number {
  if (natural === 0) return 0;
  const em = natural / NATURAL;
  return em * lastLine(height / em, descent / em);
}

/** The baseline of a character's face on its line, before any shift moves the character. */
const baseOf = (setting: Setting, { drop }: SetLine, part: Part): number =>
  drop + sinkOf(setting, part);

function glyphsOf(setting: Setting, line: SetLine): readonly Glyph[] {
  const { model, stacked, turned } = setting;
  const { chars, starts, marker, offset, drop, left } = line;
  const out: Glyph[] = [];
  if (marker !== undefined) {
    const { run, at } = marker;
    const part = model.markerTurned === 'as text is' ? run : (chars[0] ?? run);
    let along = at + (model.markerTravels ? offset : 0);
    for (const char of run.text) {
      out.push({ char, along, across: baseOf(setting, line, part) });
      along += (advanceIn(run.face, char) ?? 0) * run.size;
    }
  }
  let sideways = left + offset;
  chars.forEach((one, i) => {
    const { char, run, size, advance } = one;
    const start = starts[i] ?? null;
    const rise = riseOf(one);
    const upright = turned && isUpright(char);
    const asked = model.centredAt === 'asked' ? { ...one, size: run.size } : one;
    let along = start;
    let across = baseOf(setting, line, asked) - rise;
    if (stacked) {
      along = (start ?? 0) + (advance ?? 0) - faceBox(setting, run.face).descent * size;
      across = drop + glyphWidth(one) / 2 - rise;
    } else if (upright && model.uprightRise === 'along') {
      along = (start ?? 0) - rise;
      across += rise;
    } else if (turned && !upright && model.sidewaysFrom === 'the start of the line') {
      along = sideways;
    }
    if (!isBlank(one) && !isCombining(char)) out.push({ char, along, across });
    if (!upright) sideways += advance ?? 0;
  });
  return out;
}

/** The characters of one run that share a line: `[from, to)`. */
interface Stretch {
  readonly run: BodyRun;
  readonly first: Char;
  readonly from: number;
  readonly to: number;
}

function stretchesOf({ chars }: Line): readonly Stretch[] {
  const out: Stretch[] = [];
  chars.forEach((first, i) => {
    const open = out.at(-1);
    if (open?.run === first.run) out[out.length - 1] = { ...open, to: i + 1 };
    else out.push({ run: first.run, first, from: i, to: i + 1 });
  });
  return out;
}

function litOn(setting: Setting, line: SetLine, height: number): readonly Painted[] {
  const { model, turned, stacked } = setting;
  const { chars, seen, starts, marker, closing, drop, descent } = line;
  /** How far a face's box reaches above the baseline and below, its line at single spacing. */
  const reachOf = (part: Part): readonly [above: number, below: number] => {
    const below = turned
      ? (NATURAL / 2) * part.size - sinkOf(setting, part)
      : NATURAL * part.size * shareOf(setting, part.face);
    return [boxOf(setting, part) - below, below];
  };
  const parts: readonly Part[] = [
    ...chars,
    ...(model.markLit ? markPart(line, 'the run before it, by its own shift') : []),
    ...(marker !== undefined && model.markerLit ? [marker.run] : []),
  ];
  const tall = largestOf(parts.map((part) => boxOf(setting, part)));
  const tallest = parts.find((part) => boxOf(setting, part) === tall) as Part;
  const lights = { wrapped: !closing, 'every one': true, none: false }[model.spacesLit];
  const end = lights ? chars.length : seen;
  /** The width of a column's highlight, which lies about its middle. */
  const columnBand = (one: Char): number => {
    const marks = model.markLit ? markPart(line, 'the run before it, by its own shift') : [];
    const cells = [
      ...(model.columnLitBy === 'its cells about the glyphs lit'
        ? chars.slice(0, end).filter(({ run }) => run.lit !== undefined)
        : chars),
      ...marks.map((mark) => ({ ...mark, char: ' ' })),
    ].map((part) => ({ cell: CELL * boxOf(setting, part), width: glyphWidth(part) }));
    const most = (of: (part: (typeof cells)[number]) => number): number => largestOf(cells.map(of));
    const widest = most(({ cell }) => cell);
    const spread = most(({ width }) => width) + most(({ width }) => -width);
    switch (model.columnLitBy) {
      case 'its cells about their glyphs':
      case 'its cells about the glyphs lit':
        return (
          most(({ cell, width }) => cell + width) / 2 + most(({ cell, width }) => cell - width) / 2
        );
      case 'its widest cell':
        return widest;
      case "each run's own cell":
        return CELL * boxOf(setting, one);
      case "its widest cell and half its widths' spread":
        return widest + spread / 2;
    }
  };
  const bandOf = (one: Char): readonly [number, number] => {
    if (stacked) return [drop - columnBand(one) / 2, drop + columnBand(one) / 2];
    const base = baseOf(setting, line, one);
    const { ascent, descent: below } = faceBox(setting, one.face);
    switch (model.litBy) {
      case 'every box on the line':
        return [
          base - largestOf(parts.map((part) => reachOf(part)[0])),
          base + largestOf(parts.map((part) => reachOf(part)[1])),
        ];
      case 'the tallest box':
        return [base - reachOf(tallest)[0], base + reachOf(tallest)[1]];
      case "the line's own height":
        return [0, height];
      case "its run's box about its baseline":
        return [base - riseOf(one) - ascent * one.size, base - riseOf(one) + below * one.size];
      case "the line's descent and the tallest box":
        return [drop + descent - tall, drop + descent];
    }
  };
  return stretchesOf(line).flatMap(({ run, first, from, to }): Painted[] =>
    run.lit === undefined || from >= end
      ? []
      : [
          {
            color: run.lit,
            along: [starts[from] ?? null, starts[Math.min(to, end)] ?? null],
            across: bandOf(first),
          },
        ],
  );
}

/** One run's own rule on a line, in points from the line's top. */
interface OwnRule extends Stretch {
  readonly base: number;
  readonly width: number;
  readonly rule: FaceRule;
}

function ownRules(
  setting: Setting,
  line: SetLine,
  kind: 'underline' | 'strike',
): readonly OwnRule[] {
  const { model, stacked } = setting;
  const { chars, seen, starts, justified, drop } = line;
  const closing = { 'unless stretched': !justified, always: true, never: false };
  /** The side of a column's glyphs that takes a baseline's place, of those a run covers. */
  const sideOf = (from: number, to: number): number => {
    const own = chars.slice(from, Math.min(to, seen));
    const reach = {
      'the glyph': largestOf(own.map(glyphWidth)) / 2,
      'the middle': 0,
      'the cell': largestOf(own.map((one) => CELL * boxOf(setting, one))) / 2,
    };
    return drop + reach[model.columnRuledFrom];
  };
  /** The bottom of a run's own natural line, which its glyphs are centred in unless it is level. */
  const bottomOf = (part: Part): number =>
    stacked
      ? drop + (CELL * boxOf(setting, part)) / 2
      : isCentred(setting)
        ? drop + (NATURAL * part.size) / 2
        : drop + NATURAL * part.size * shareOf(setting, part.face);
  return stretchesOf(line).flatMap((stretch): OwnRule[] => {
    const { run, first, from, to } = stretch;
    const rule = setting.faces[run.face]?.rules?.[kind];
    if (rule === undefined || (kind === 'underline' ? run.underline : run.struck) === undefined)
      return [];
    if (from >= seen && !model.closingRunWeighed) return [];
    const drawn = isShifted(run) || model.capsRuledAt === 'drawn';
    const size = drawn ? first.size : run.size;
    const end = closing[model.closingWeighed] ? to : Math.max(from, Math.min(to, seen));
    const base = stacked ? sideOf(from, to) : baseOf(setting, line, first);
    const thickness = rule.thickness * size;
    const room =
      kind === 'underline' && model.ruledWithin === "its run's own line"
        ? bottomOf({ face: run.face, size }) - base - thickness
        : Infinity;
    return [
      {
        ...stretch,
        base: base - riseOf(first),
        width: (starts[end] ?? 0) - (starts[from] ?? 0),
        rule: { offset: Math.min(rule.offset * size, room), thickness },
      },
    ];
  });
}

/** A list cut wherever two neighbours are told apart. */
function cutWhere<T>(items: readonly T[], apart: (one: T, next: T) => boolean): readonly T[][] {
  const out: T[][] = [];
  for (const item of items) {
    const open = out.at(-1);
    if (open === undefined || apart(open.at(-1) as T, item)) out.push([item]);
    else open.push(item);
  }
  return out;
}

/** Whether two neighbours are ruled in one colour and one kind. */
const isAlike = ({ run: a }: OwnRule, { run: b }: OwnRule): boolean =>
  a.underline === b.underline && a.color === b.color;

/** Underlined neighbours, whose rules have one place; a subscript's has its own. */
function groupsOf(rules: readonly OwnRule[], model: BodyModel): readonly (readonly OwnRule[])[] {
  const lowered = ({ run }: OwnRule): boolean => !model.subscriptsShare && (run.shift ?? 0) < 0;
  const out: OwnRule[][] = [];
  for (const one of rules) {
    const open = out.at(-1);
    const beside = open?.at(-1);
    const together =
      open !== undefined &&
      beside?.to === one.from &&
      (model.ruledTogether === 'every neighbour' || isAlike(beside, one)) &&
      !lowered(beside) &&
      !lowered(one);
    if (together) open.push(one);
    else out.push([one]);
  }
  return out;
}

/** The one rule a group of neighbours has. */
function sharedRule(
  { model, turned, stacked }: Setting,
  group: readonly OwnRule[],
): Pick<OwnRule, 'base' | 'rule'> {
  const level = group.filter(({ run }) => !isShifted(run));
  const shiftedCount = stacked ? model.columnShifted : model.shiftedUnderlines;
  const counted = level.length === 0 || shiftedCount ? group : level;
  const most = (by: (one: OwnRule) => number): OwnRule =>
    counted.reduce((a, b) => (by(b) > by(a) ? b : a));
  const mean = (weight: (one: OwnRule) => number): Pick<OwnRule, 'base' | 'rule'> => {
    const total = counted.reduce((sum, one) => sum + weight(one), 0);
    const of = (value: (one: OwnRule) => number): number =>
      counted.reduce((sum, one) => sum + weight(one) * value(one), 0) / total;
    return {
      base: of(({ base }) => base),
      rule: {
        offset: of(({ rule }) => rule.offset),
        thickness: of(({ rule }) => rule.thickness),
      },
    };
  };
  const widthOf = ({ width }: OwnRule): number => width;
  const choices = {
    "the deepest's": () => most(({ base }) => base),
    "the first's": () => counted[0] as OwnRule,
    "the widest's": () => most(widthOf),
    "the largest's": () => most(({ run }) => run.size),
    'by width': () => mean(widthOf),
    evenly: () => mean(() => 1),
    'one each': () => counted[0] as OwnRule,
  };
  if (stacked) return choices[model.columnUnderline]();
  if (turned) return choices[model.turnedUnderlines]();
  return level.length === 0 ? choices["the deepest's"]() : choices[model.underlines]();
}

/** The bar across each glyph of a stacked column, at its own baseline. */
function crossedOn(setting: Setting, line: SetLine): readonly Painted[] {
  const { model } = setting;
  const { chars, seen, starts, drop } = line;
  return chars.slice(0, seen).flatMap((one, i): Painted[] => {
    const { run, size, face, advance } = one;
    const strike = setting.faces[face]?.rules?.strike;
    if (run.struck === undefined || strike === undefined) return [];
    if (isSpace(one) && !model.columnSpacesStruck) return [];
    const at = (starts[i] ?? 0) + (advance ?? 0) - faceBox(setting, face).descent * size;
    const ruledAt = model.columnStruck === 'across, as asked' && !isShifted(run) ? run.size : size;
    const top = at + strike.offset * ruledAt;
    const middle = drop - riseOf(one);
    const half = glyphWidth(one) / 2;
    return [
      {
        color: run.color ?? '000000',
        along: [top, top + strike.thickness * ruledAt],
        across: [middle - half, middle + half],
      },
    ];
  });
}

function ruledOn(setting: Setting, line: SetLine): readonly Painted[] {
  const { model, stacked } = setting;
  const { chars, seen, starts, drop, descent } = line;
  /** The parts of `[from, to)` a rule covers: none of the spaces the line closes with. */
  const covered = (from: number, to: number): readonly (readonly [number, number])[] => {
    const end = Math.min(to, seen);
    if (model.ruledTo === 'the line') return from < end ? [[from, end]] : [];
    const words: [number, number][] = [];
    for (let i = from; i < end; i += 1) {
      if (isSpace(chars[i] as Char)) continue;
      const open = words.at(-1);
      if (open?.[1] === i) open[1] = i + 1;
      else words.push([i, i + 1]);
    }
    const last = words.at(-1);
    return last === undefined || model.ruledTo === 'the word' ? words : [[from, last[1]]];
  };
  /** Each rail's top and bottom, below the baseline. */
  const railsOf = (
    kind: BodyRun['underline'],
    { offset, thickness }: FaceRule,
  ): readonly (readonly [number, number])[] => {
    const end = offset + thickness;
    if (kind === 'heavy') return [[offset - thickness, end - thickness / 2]];
    if (kind !== 'dbl') return [[offset, end]];
    return [
      [offset - thickness, offset - thickness / 2],
      [end - thickness / 2, end],
    ];
  };
  const painted = (
    { run, from, to }: Pick<OwnRule, 'run' | 'from' | 'to'>,
    kind: BodyRun['underline'],
    { base, rule }: Pick<OwnRule, 'base' | 'rule'>,
  ): Painted[] =>
    covered(from, to).flatMap(([a, b]) =>
      railsOf(kind, rule).map(([top, bottom]) => ({
        color: run.color ?? '000000',
        along: [starts[a] ?? null, starts[b] ?? null] as const,
        across: [base + top, base + bottom] as const,
      })),
    );
  const underlines = ownRules(setting, line, 'underline');
  const groups =
    model.underlines === 'one each' ? underlines.map((one) => [one]) : groupsOf(underlines, model);
  return [
    ...groups.flatMap((group) => {
      const shared = sharedRule(setting, group);
      const { base, rule } = shared;
      const room =
        model.ruledWithin === 'the line' ? drop + descent - base - rule.thickness : Infinity;
      const place = { base, rule: { ...rule, offset: Math.min(rule.offset, room) } };
      return cutWhere(group, (one, next) => !isAlike(one, next)).flatMap((alike) => {
        const [first, last] = [alike[0], alike.at(-1)] as [OwnRule, OwnRule];
        return painted({ ...first, to: last.to }, first.run.underline, place);
      });
    }),
    ...(stacked && model.columnStruck !== 'down the column'
      ? crossedOn(setting, line)
      : ownRules(setting, line, 'strike').flatMap((one) => painted(one, 'sng', one))),
  ];
}

/** Where a body draws its glyphs and paints its rules and highlights, and how tall it is. */
export function bodyOf(
  { paras, width, vert, kept = false, centred = false, unwrapped = false }: BodyProbe,
  model: BodyModel,
  faces: Readonly<Record<string, Face>>,
): { glyphs: readonly Glyph[]; painted: readonly Painted[]; height: number | null } {
  const setting: Setting = {
    model,
    faces,
    stacked: vert === 'wordArtVert' || vert === 'wordArtVertRtl',
    turned: vert === 'eaVert' || vert === 'mongolianVert',
    mirrored: vert === 'mongolianVert' || vert === 'wordArtVert',
    column: vert === undefined ? width : HEIGHT,
    unwrapped,
  };
  const { mirrored } = setting;
  const glyphs: Glyph[] = [];
  const painted: Painted[] = [];
  const edges: (readonly [number, number])[] = [];
  let at = 0;
  paras.forEach((para, index) => {
    const lines = linesOf(setting, para);
    const spaceOf = (spacing: Spacing | undefined, line: Line | undefined): number => {
      if (spacing === undefined || line === undefined) return 0;
      return 'pts' in spacing ? spacing.pts : (spacing.pct / 100) * naturalOf(setting, line);
    };
    const closes = index === paras.length - 1;
    const before = index > 0 || kept ? spaceOf(para.before, lines[0]) : 0;
    const after = !closes || kept ? spaceOf(para.after, lines.at(-1)) : 0;
    const swaps = mirrored && model.spaceSwaps;
    at += swaps ? after : before;
    lines.forEach((loose, n) => {
      const line = setLine(setting, loose, para);
      const { height, descent } = line;
      edges.push(line.edges);
      const ends = closes && n === lines.length - 1 && !kept;
      const box = ends ? trimmedHeight(naturalOf(setting, loose), height, descent) : height;
      const across = (from: number): number => at + (mirrored ? box - from : from);
      const placed = (one: Painted): Painted => {
        const [top, bottom] = one.across;
        const sides = [across(top), across(bottom)] as const;
        return { ...one, across: mirrored ? [sides[1], sides[0]] : sides };
      };
      glyphs.push(
        ...glyphsOf(setting, line).map((one) => ({ ...one, across: across(one.across) })),
      );
      painted.push(...[...litOn(setting, line, box), ...ruledOn(setting, line)].map(placed));
      at += box;
    });
    at += swaps ? before : after;
  });
  const asOne = {
    'anchored so or all centred': centred || paras.every(({ align }) => align === 'ctr'),
    'anchored so': centred,
    none: false,
  }[model.blockCentred];
  const from = Math.min(...edges.map(([start]) => start));
  const to = largestOf(edges.map(([, end]) => end));
  const shift = asOne ? (setting.column - from - to) / 2 : 0;
  const moved = (along: number | null): number | null => (along === null ? null : along + shift);
  return {
    glyphs: glyphs.map((one) => ({ ...one, along: moved(one.along) })),
    painted: painted.map((one) => ({
      ...one,
      along: [moved(one.along[0]), moved(one.along[1])] as const,
    })),
    height: vert === undefined ? at : null,
  };
}
