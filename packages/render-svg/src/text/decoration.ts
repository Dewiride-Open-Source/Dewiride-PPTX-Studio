/**
 * What a line has under, through and behind its text: rules and highlights, already placed. T15.
 */

import {
  CENTRED_SPLIT,
  centredDrop,
  columnHighlightReach,
  highlightReach,
  naturalDescent,
  strikeRules,
  underlineRules,
  type DrawnRule,
  type HighlightReach,
  type RuledRun,
} from '@pptx-studio/text';
import type { Rgba } from '@pptx-studio/paint';

import {
  cellOf,
  cutWhere,
  glyphWidthOf,
  isShifted,
  isSpace,
  penOf,
  riseOf,
  type Char,
  type LineTools,
  type SetChars,
  type Stance,
  type Style,
} from './pieces.js';

/** One rule under or through a line, in points from the line's left edge and its baseline. */
export interface TextRule {
  readonly leftPt: number;
  readonly widthPt: number;
  /** The rule's top edge below the baseline; a strikethrough's is negative. */
  readonly topPt: number;
  readonly thickness: number;
  readonly pattern: DrawnRule['pattern'];
  readonly wavy: boolean;
  /** `null` where nothing in the cascade named a colour. */
  readonly color: Rgba | null;
}

/** One highlight behind a line, in points from the line's left edge and its baseline. */
export interface TextHighlight {
  readonly leftPt: number;
  readonly widthPt: number;
  /** Its top edge below the baseline, which it rises above. */
  readonly topPt: number;
  readonly heightPt: number;
  readonly color: Rgba;
}

/** The characters of one run that share a line: `[from, to)`. */
interface Stretch {
  readonly from: number;
  readonly to: number;
  /** How its first character is drawn, which places the run. */
  readonly style: Style;
}

function stretchesOf({ chars }: SetChars): readonly Stretch[] {
  let from = 0;
  return cutWhere(chars, (a, b) => a.style.run !== b.style.run).map((own) => {
    const stretch = { from, to: from + own.length, style: own[0].style };
    from = stretch.to;
    return stretch;
  });
}

/** How far a run's baseline lies below its line's, or below the middle of a turned one. */
const dropOf = (style: Style, stance: Stance): number =>
  (stance === 'turned' ? centredDrop(style.sizePt, style.box) : 0) - riseOf(style.run);

/** The size a rule follows: the one asked for, whatever small capitals draw, unless it is shifted. */
const ruledSizeOf = ({ run, sizePt }: Style): number =>
  isShifted(run) ? sizePt : run.font.sz / 100;

const isOneColor = (a: Rgba | null, b: Rgba | null): boolean =>
  a === b || (a !== null && b !== null && a.r === b.r && a.g === b.g && a.b === b.b && a.a === b.a);

const isUnderlined = ({ run }: Style): boolean => (run.underline ?? 'none') !== 'none';
const isStruck = ({ run }: Style): boolean => (run.strike ?? 'noStrike') !== 'noStrike';

/** Whether two underlined runs have one place for their rules: neighbours, neither a subscript. */
const sharePlace = (a: Stretch, b: Stretch): boolean =>
  a.to === b.from && a.style.run.baseline >= 0 && b.style.run.baseline >= 0;

/** Whether what is under two such runs is one rule. */
const shareRule = ({ style: { run: a } }: Stretch, { style: { run: b } }: Stretch): boolean =>
  a.underline === b.underline && isOneColor(a.color, b.color);

/** A run as an underline sees it. A stacked one stands on the left side of its widest glyph. */
function ruledRun(own: Stretch, line: SetChars, stance: Stance, tools: LineTools): RuledRun {
  const { chars, seen, sharePt, startOf } = line;
  const { run, font, box } = own.style;
  const sizePt = ruledSizeOf(own.style);
  const shared = {
    rules: tools.rulesFor(font.family),
    sizePt,
    // The spaces a line closes with weigh as any others, unless the line is stretched (T15).
    widthPt: startOf(sharePt > 0 ? Math.min(own.to, seen) : own.to) - startOf(own.from),
  };
  if (stance === 'stacked') {
    const widths = chars
      .slice(own.from, Math.min(own.to, seen))
      .map((one) => glyphWidthOf(one, tools));
    const halfPt = Math.max(...widths) / 2;
    const belowPt = cellOf({ sizePt, box }) / 2 - halfPt;
    return { ...shared, risePt: riseOf(run) - halfPt, belowPt, shifted: false };
  }
  const dropPt = dropOf(own.style, stance);
  const sunkPt = dropPt + riseOf(run);
  const linePt = naturalDescent(sizePt, stance === 'turned' ? CENTRED_SPLIT : box);
  return { ...shared, risePt: -dropPt, belowPt: linePt - sunkPt, shifted: isShifted(run) };
}

/** The bars across a stacked glyph, as wide as it is, where a level one is struck (T15). */
function crossing(one: Char, startPt: number, tools: LineTools): readonly TextRule[] {
  const { style } = one;
  const { run, font, sizePt } = style;
  const widthPt = glyphWidthOf(one, tools);
  const pen = penOf(one, 'stacked', -riseOf(run), tools);
  return strikeRules(run.strike, sizePt, tools.rulesFor(font.family)).map((bar) => ({
    leftPt: startPt + pen.alongPt + bar.top,
    widthPt: bar.thickness,
    topPt: pen.acrossPt - widthPt,
    thickness: widthPt,
    pattern: bar.pattern,
    wavy: bar.wavy,
    color: run.color,
  }));
}

/** Every rule of a line, each under or through all but the spaces the line closes with. */
export function rulesOf(line: SetChars, stance: Stance, tools: LineTools): readonly TextRule[] {
  const { chars, seen, startOf } = line;
  const stretches = stretchesOf(line).filter(({ from }) => from < seen);
  const placed = (from: number, to: number, color: Rgba | null, drawn: DrawnRule): TextRule => {
    const leftPt = startOf(from);
    return {
      leftPt,
      widthPt: startOf(Math.min(to, seen)) - leftPt,
      topPt: drawn.top,
      thickness: drawn.thickness,
      pattern: drawn.pattern,
      wavy: drawn.wavy,
      color,
    };
  };

  const underlined = stretches.filter(({ style }) => isUnderlined(style));
  const under = cutWhere(underlined, (a, b) => !sharePlace(a, b)).flatMap((group) => {
    const runs = group.map((own) => ruledRun(own, line, stance, tools));
    return cutWhere(group, (a, b) => !shareRule(a, b)).flatMap((alike) => {
      const [{ from, to, style }] = alike;
      return underlineRules(style.run.underline, runs, stance !== 'level').map((drawn) =>
        placed(from, alike.at(-1)?.to ?? to, style.run.color, drawn),
      );
    });
  });
  if (stance === 'stacked') {
    const across = chars.flatMap((one, index) =>
      index < seen && !isSpace(one) && isStruck(one.style)
        ? crossing(one, startOf(index), tools)
        : [],
    );
    return [...under, ...across];
  }
  const struck = stretches.filter(({ style }) => isStruck(style));
  const through = struck.flatMap(({ from, to, style }) => {
    const { run, font } = style;
    return strikeRules(run.strike, ruledSizeOf(style), tools.rulesFor(font.family)).map((drawn) =>
      placed(from, to, run.color, { ...drawn, top: drawn.top + dropOf(style, stance) }),
    );
  });
  return [...under, ...through];
}

/** The mark that closes a row: a face at a size, which is as wide as a space of it. */
export type Mark = Pick<Style, 'box' | 'font' | 'sizePt'>;

/** How far a line's highlights reach, which every face on it has a say in, and its mark. */
function reachOf(
  chars: readonly Char[],
  stance: Stance,
  mark: Mark | null,
  tools: Pick<LineTools, 'measurer'>,
): HighlightReach {
  const marks = mark === null ? [] : [{ char: ' ', style: mark }];
  const all = [...chars, ...marks];
  if (stance !== 'stacked') {
    return highlightReach([...new Set(all.map(({ style }) => style))], stance === 'turned');
  }
  return columnHighlightReach(
    all.map((one) => ({ cellPt: cellOf(one.style), widthPt: glyphWidthOf(one, tools) })),
  );
}

/**
 * Every highlight of a line, each a band as deep as the line's own faces ask for.
 *
 * It covers the spaces a line wraps at, but not those before a break or a paragraph's end, and
 * does not rise with a run that is shifted.
 */
export function highlightsOf(
  line: SetChars,
  stance: Stance,
  /** What closes the line, where it does not wrap. */
  mark: Mark | null,
  tools: Pick<LineTools, 'measurer'>,
): readonly TextHighlight[] {
  const { chars, seen, startOf } = line;
  const end = mark === null ? chars.length : seen;
  const lit = stretchesOf(line).filter(({ from, style }) => from < end && style.run.highlight);
  if (lit.length === 0) return [];
  const reach = reachOf(chars, stance, mark, tools);
  return lit.flatMap(({ from, to, style }) => {
    const { highlight } = style.run;
    if (highlight === null) return [];
    const leftPt = startOf(from);
    const centrePt = stance === 'turned' ? centredDrop(style.sizePt, style.box) : 0;
    return [
      {
        leftPt,
        widthPt: startOf(Math.min(to, end)) - leftPt,
        topPt: centrePt - reach.abovePt,
        heightPt: reach.abovePt + reach.belowPt,
        color: highlight,
      },
    ];
  });
}
