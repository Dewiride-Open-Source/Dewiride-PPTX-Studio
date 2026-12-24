/**
 * What a line has under, through and behind its text: rules and highlights, already placed. T15.
 */

import {
  centredDrop,
  highlightReach,
  strikeRules,
  underlineRules,
  type DrawnRule,
  type HighlightReach,
} from '@pptx-studio/text';
import type { Rgba } from '@pptx-studio/paint';

import { RenderError } from '../errors.js';

import {
  cutWhere,
  isShifted,
  riseOf,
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

const isAlike = (a: Rgba | null, b: Rgba | null): boolean =>
  a === b || (a !== null && b !== null && a.r === b.r && a.g === b.g && a.b === b.b && a.a === b.a);

/** Whether two neighbours have one underline: alike in kind and colour, and neither a subscript. */
const shareRule = (a: Stretch, b: Stretch): boolean => {
  const [one, next] = [a.style.run, b.style.run];
  return (
    a.to === b.from &&
    one.underline === next.underline &&
    isAlike(one.color, next.color) &&
    one.baseline >= 0 &&
    next.baseline >= 0
  );
};

/**
 * Every rule of a line, each under or through all but the spaces the line closes with.
 *
 * A rule follows the size a run asks for, whatever `cap="small"` draws, unless a shift shrinks it.
 */
export function rulesOf(
  line: SetChars,
  stance: Stance,
  { rulesFor }: Pick<LineTools, 'rulesFor'>,
): readonly TextRule[] {
  const { chars, seen, sharePt, startOf } = line;
  const stretches = stretchesOf(line).filter(({ from }) => from < seen);
  const sizeOf = ({ run, sizePt }: Style): number => (isShifted(run) ? sizePt : run.font.sz / 100);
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

  const underlined = stretches.filter(({ style: { run } }) => (run.underline ?? 'none') !== 'none');
  const under = cutWhere(underlined, (a, b) => !shareRule(a, b)).flatMap((group) => {
    const [{ from, style }] = group;
    const to = group.at(-1)?.to ?? from;
    const runs = group.map((own) => ({
      rules: rulesFor(own.style.font.family),
      sizePt: sizeOf(own.style),
      risePt: -dropOf(own.style, stance),
      // The spaces a line closes with weigh as any others, unless the line is stretched (T15).
      widthPt: startOf(sharePt > 0 ? Math.min(own.to, seen) : own.to) - startOf(own.from),
      shifted: isShifted(own.style.run),
    }));
    return underlineRules(style.run.underline, runs, stance === 'turned').map((drawn) =>
      placed(from, to, style.run.color, drawn),
    );
  });
  const through = stretches.flatMap(({ from, to, style }) => {
    const { run, font } = style;
    if ((run.strike ?? 'noStrike') === 'noStrike') return [];
    return strikeRules(run.strike, sizeOf(style), rulesFor(font.family)).map((drawn) =>
      placed(from, to, run.color, { ...drawn, top: drawn.top + dropOf(style, stance) }),
    );
  });

  if (stance === 'stacked' && under.length + through.length > 0) {
    throw new RenderError(
      'RENDER_TEXT_UNSUPPORTED',
      'an underline or strikethrough on a WordArt column is not drawn',
      chars.map(({ char }) => char).join(''),
    );
  }
  return [...under, ...through];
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
  {
    sizes,
    closes,
    columnPt,
  }: {
    /** Each face the line holds, with the mark that closes it. */
    readonly sizes: readonly Pick<Style, 'box' | 'sizePt'>[];
    readonly closes: boolean;
    /** The widest cell of a stacked line, which is all of its band. */
    readonly columnPt: number;
  },
): readonly TextHighlight[] {
  const { chars, seen, startOf } = line;
  const end = closes ? seen : chars.length;
  const lit = stretchesOf(line).filter(({ from, style }) => from < end && style.run.highlight);
  if (lit.length === 0) return [];
  const reach: HighlightReach =
    stance === 'stacked'
      ? { abovePt: columnPt / 2, belowPt: columnPt / 2 }
      : highlightReach(sizes, stance === 'turned');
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
