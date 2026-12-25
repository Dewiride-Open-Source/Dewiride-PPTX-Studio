/**
 * The rules `a:rPr/@u` and `@strike` draw, the band a highlight fills, and where all three go.
 *
 * CSS draws none of them there: `text-decoration` agrees with PowerPoint on no measured face, on
 * offset or thickness (T8, ADR 0034), and an element's background is its font's own box (ADR 0067).
 */

import { TextError } from '../errors.js';
import {
  CENTRED_SPLIT,
  centredDrop,
  naturalDescent,
  type BaselineSplit,
} from '../lines/baseline.js';

import { MEASURED_FACE_RULES, type FaceRules, type RuleMetrics } from './face-rules.gen.js';

export { MEASURED_FACE_RULES, type FaceRules, type RuleMetrics };

/** `ST_TextUnderlineType`. */
export type Underline =
  | 'none'
  | 'words'
  | 'sng'
  | 'dbl'
  | 'heavy'
  | 'dotted'
  | 'dottedHeavy'
  | 'dash'
  | 'dashHeavy'
  | 'dashLong'
  | 'dashLongHeavy'
  | 'dotDash'
  | 'dotDashHeavy'
  | 'dotDotDash'
  | 'dotDotDashHeavy'
  | 'wavy'
  | 'wavyHeavy'
  | 'wavyDbl';

/** `ST_TextStrikeType`. */
export type Strike = 'noStrike' | 'sngStrike' | 'dblStrike';

/** How a rule is painted along its length. */
export type RulePattern = 'solid' | 'dotted' | 'dashed' | 'longDashed' | 'dotDash' | 'dotDotDash';

/** One drawn rule, in points below a baseline: its line's under a run, its run's own through one. */
export interface DrawnRule {
  /** The rule's top edge; a strikethrough's is negative. */
  readonly top: number;
  readonly thickness: number;
  readonly pattern: RulePattern;
  /** Drawn as a wave rather than a straight rail. */
  readonly wavy: boolean;
}

/**
 * What to use for a typeface nobody measured: Arial's, taken by name so that a guess is the
 * caller's own.
 */
export const APPROXIMATE_FACE_RULES: FaceRules = {
  underline: { offset: 0.103, thickness: 0.075 },
  strike: { offset: -0.2595, thickness: 0.05 },
};

/** The rules measured for a typeface, or an error naming what is missing. */
export function faceRules(typeface: string): FaceRules {
  const rules = MEASURED_FACE_RULES[typeface];
  if (rules === undefined) {
    throw new TextError(
      'TEXT_FACE_METRICS',
      `no measured underline or strike metrics for ${typeface}; pass APPROXIMATE_FACE_RULES deliberately if that is what you want`,
      typeface,
    );
  }
  return rules;
}

/** Whether this typeface was one of the eight measured. */
export function hasFaceRules(typeface: string): boolean {
  return Object.hasOwn(MEASURED_FACE_RULES, typeface);
}

const PATTERNS: Readonly<Record<string, RulePattern>> = {
  dotted: 'dotted',
  dottedHeavy: 'dotted',
  dash: 'dashed',
  dashHeavy: 'dashed',
  dashLong: 'longDashed',
  dashLongHeavy: 'longDashed',
  dotDash: 'dotDash',
  dotDashHeavy: 'dotDash',
  dotDotDash: 'dotDotDash',
  dotDotDashHeavy: 'dotDotDash',
};

const HEAVY = new Set([
  'heavy',
  'dottedHeavy',
  'dashHeavy',
  'dashLongHeavy',
  'dotDashHeavy',
  'dotDotDashHeavy',
  'wavyHeavy',
]);

const WAVY = new Set(['wavy', 'wavyHeavy', 'wavyDbl']);

const DOUBLE = new Set(['dbl', 'wavyDbl']);

function checkSize(sizePt: number): number {
  if (!Number.isFinite(sizePt) || sizePt <= 0) {
    throw new TextError(
      'TEXT_SIZE',
      `font size ${String(sizePt)} is not a positive size`,
      String(sizePt),
    );
  }
  return sizePt;
}

/** One run under a rule its neighbours share. */
export interface RuledRun {
  readonly rules: FaceRules;
  /** The size its own rule follows: the one it asks for, or is drawn at where it is shifted. */
  readonly sizePt: number;
  /** Its baseline above its line's. */
  readonly risePt: number;
  /** How far its own natural line goes on below that baseline, which its rule stays within (T15). */
  readonly belowPt: number;
  /** How much of its line it covers, which is what it counts for. */
  readonly widthPt: number;
  /** Whether it counts for nothing beside a run that is not: a superscript, unless stacked. */
  readonly shifted: boolean;
}

/** Where a plain rule lies: its top edge below the line's baseline, and its thickness. */
type RulePlace = Pick<DrawnRule, 'top' | 'thickness'>;

/** What a run's own underline would be, were it alone. */
function ownPlace({ rules: { underline }, sizePt, risePt, belowPt }: RuledRun): RulePlace {
  const thickness = underline.thickness * checkSize(sizePt);
  return { top: Math.min(underline.offset * sizePt, belowPt - thickness) - risePt, thickness };
}

/** The rule of the run whose baseline lies deepest, the first of several. */
function deepestPlace(runs: readonly RuledRun[]): RulePlace | undefined {
  const depth = Math.min(...runs.map(({ risePt }) => risePt));
  const deepest = runs.find(({ risePt }) => risePt === depth);
  return deepest === undefined ? undefined : ownPlace(deepest);
}

/** The mean of the runs' own rules, by the width each covers; none where they cover nothing. */
function meanPlace(runs: readonly RuledRun[]): RulePlace | undefined {
  const total = runs.reduce((sum, { widthPt }) => sum + widthPt, 0);
  if (!(total > 0)) return undefined;
  let top = 0;
  let thickness = 0;
  for (const run of runs) {
    const own = ownPlace(run);
    top += (own.top * run.widthPt) / total;
    thickness += (own.thickness * run.widthPt) / total;
  }
  return { top, thickness };
}

/**
 * The rules an `@u` value draws under neighbouring runs, in points below their line's baseline.
 *
 * One place at the mean of their own by width, or where glyphs are centred on their line, and under
 * superscripts alone, that of the deepest baseline (T15). Heavy and double ones are cut from it (T8).
 */
export function underlineRules(
  underline: Underline | undefined,
  runs: readonly RuledRun[],
  centred = false,
): readonly DrawnRule[] {
  const kind = underline ?? 'none';
  if (kind === 'none') return [];
  const level = runs.filter(({ shifted }) => !shifted);
  const counted = level.length === 0 ? runs : level;
  const place = centred || level.length === 0 ? deepestPlace(counted) : meanPlace(counted);
  if (place === undefined) return [];
  const { top, thickness } = place;
  const pattern = PATTERNS[kind] ?? 'solid';
  const wavy = WAVY.has(kind);

  if (DOUBLE.has(kind)) {
    return [
      { top: top - thickness, thickness: thickness / 2, pattern, wavy },
      { top: top + thickness / 2, thickness: thickness / 2, pattern, wavy },
    ];
  }
  if (HEAVY.has(kind)) {
    return [{ top: top - thickness, thickness: thickness * 1.5, pattern, wavy }];
  }
  return [{ top, thickness, pattern, wavy }];
}

/** How far a line's highlights reach from the baseline of the run they are on. */
export interface HighlightReach {
  readonly abovePt: number;
  readonly belowPt: number;
}

/**
 * The band every highlight on a line fills, which is as tall for one run as for another (T15).
 *
 * It holds the box of each face on the line and of the mark that closes it, every one hung from its
 * natural descent, or in a turned line, where glyphs are centred, from half its natural line.
 */
export function highlightReach(
  parts: readonly { readonly box: BaselineSplit; readonly sizePt: number }[],
  turned = false,
): HighlightReach {
  let abovePt = 0;
  let belowPt = 0;
  for (const { box, sizePt } of parts) {
    const below = turned
      ? naturalDescent(sizePt, CENTRED_SPLIT) - centredDrop(sizePt, box)
      : naturalDescent(sizePt, box);
    belowPt = Math.max(belowPt, below);
    abovePt = Math.max(abovePt, (box.ascent + box.descent) * sizePt - below);
  }
  return { abovePt, belowPt };
}

/**
 * The band of a stacked column, which is centred on it: as wide as the cells of its glyphs reach
 * together where every glyph is drawn from one left side (T15).
 */
export function columnHighlightReach(
  glyphs: readonly { readonly cellPt: number; readonly widthPt: number }[],
): HighlightReach {
  const most = (sides: readonly number[]): number => Math.max(0, ...sides);
  const rightPt = most(glyphs.map(({ cellPt, widthPt }) => (cellPt + widthPt) / 2));
  const leftPt = most(glyphs.map(({ cellPt, widthPt }) => (cellPt - widthPt) / 2));
  const halfPt = (rightPt + leftPt) / 2;
  return { abovePt: halfPt, belowPt: halfPt };
}

/**
 * The rules a `@strike` value draws through one run, in points below that run's own baseline.
 *
 * `dblStrike` is two rails of the plain thickness, one thickness either side of the single one (T8).
 */
export function strikeRules(
  strike: Strike | undefined,
  sizePt: number,
  rules: FaceRules,
): readonly DrawnRule[] {
  const kind = strike ?? 'noStrike';
  if (kind === 'noStrike') return [];
  checkSize(sizePt);
  const top = rules.strike.offset * sizePt;
  const thickness = rules.strike.thickness * sizePt;
  if (kind === 'dblStrike') {
    return [
      { top: top - thickness, thickness, pattern: 'solid', wavy: false },
      { top: top + thickness, thickness, pattern: 'solid', wavy: false },
    ];
  }
  if (kind !== 'sngStrike') {
    throw new TextError(
      'TEXT_DECORATION',
      `${String(strike)} is not an ST_TextStrikeType`,
      String(strike),
    );
  }
  return [{ top, thickness, pattern: 'solid', wavy: false }];
}
