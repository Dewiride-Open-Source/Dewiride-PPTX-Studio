/**
 * A text body into everything a layout pass needs: every property of every run, answered.
 *
 * Nothing here measures or positions; `lines.ts` and `layout.ts` do.
 */

import {
  resolveAnchor,
  resolveAnchorCtr,
  resolveBody,
  resolveBulletAutoNum,
  resolveBulletBlip,
  resolveBulletChar,
  resolveBulletColor,
  resolveBulletFont,
  resolveBulletKind,
  resolveBulletSize,
  resolveColumns,
  resolveInsets,
  resolveIndent,
  resolveMarginLeft,
  resolveParagraph,
  resolveRun,
  resolveLatinTypeface,
  resolveSize,
  resolveVertical,
  resolveWrap,
  type Caps,
  type ListStyle,
  type Paragraph,
  type Spacing,
  type Strike,
  type TextAlign,
  type TextAnchor,
  type TextBody,
  type TextContent,
  type TextContext,
  type Underline,
  type VerticalText,
} from '@pptx-studio/model';
import { resolveColor, type ColorContext, type Fill, type Rgba } from '@pptx-studio/paint';
import {
  drawableBullet,
  effectiveFontSize,
  numberParagraphs,
  storedScale,
  type BreakTailoring,
  type DrawableBullet,
  type LineSpacing,
  type ResolvedBullet,
  type RunFont,
} from '@pptx-studio/text';

import { RenderError } from '../errors.js';
import type { Placed } from '../layout.js';

/** EMU to points, which is the unit everything in this directory works in. */
const EMU_PER_POINT = 12700;

/** One piece of a paragraph, with every property already answered. */
export interface ResolvedRun {
  readonly text: string;
  /** Its size is the one drawn, after `a:normAutofit/@fontScale`. */
  readonly font: RunFont;
  /** `null` where nothing in the cascade named a colour. */
  readonly color: Rgba | null;
  readonly highlight: Rgba | null;
  readonly underline: Underline | undefined;
  readonly strike: Strike | undefined;
  readonly caps: Caps | undefined;
  /** `a:rPr/@baseline`, thousandths of a percent. */
  readonly baseline: number;
  /** `@lang` and `@altLang`, each inherited on its own (T15). */
  readonly lang: string | undefined;
  readonly altLang: string | undefined;
}

/** What stands between two `a:br`, or between one and an end of the paragraph. */
export interface ResolvedSegment {
  /** The runs that hold a character. */
  readonly runs: readonly ResolvedRun[];
  /** The break or paragraph mark that ends it, which sizes its line where there is no run. */
  readonly mark: ResolvedRun;
}

export interface ResolvedParagraph {
  readonly level: number;
  readonly align: TextAlign;
  /** `@marL`, `@marR` and `@indent`, in points. */
  readonly marginLeft: number;
  readonly marginRight: number;
  readonly indent: number;
  readonly lineSpacing: LineSpacing;
  readonly spaceBefore: LineSpacing;
  readonly spaceAfter: LineSpacing;
  /** What the cascade says of where a line may end. */
  readonly tailoring: BreakTailoring;
  /** At least one: an empty paragraph is one segment with no run. */
  readonly segments: readonly ResolvedSegment[];
  /** What is drawn in front of the first line, or null where the cascade names no bullet. */
  readonly bullet: DrawableBullet<Rgba> | null;
}

export interface ResolvedFrame {
  readonly anchor: TextAnchor;
  readonly anchorCtr: boolean;
  readonly vertical: VerticalText;
  readonly wrap: 'none' | 'square';
  /** In points, each edge on its own. */
  readonly insets: { left: number; top: number; right: number; bottom: number };
  readonly columns: number;
  readonly columnSpacing: number;
  readonly rtlColumns: boolean;
  /** `a:bodyPr/@rot` in degrees, positive clockwise. */
  readonly bodyRotation: number;
  readonly upright: boolean;
  readonly vertOverflow: 'overflow' | 'ellipsis' | 'clip';
  /** `a:normAutofit/@lnSpcReduction`, in thousandths of a percent. */
  readonly lnSpcReduction: number;
  /** Whether the first paragraph's space before and the last one's after are part of the block. */
  readonly spcFirstLastPara: boolean;
}

export interface ResolvedText {
  readonly frame: ResolvedFrame;
  readonly paragraphs: readonly ResolvedParagraph[];
}

/** A body to resolve: whose cascade it reads, and the frame it is set in. */
interface TextSource {
  readonly body: TextBody;
  readonly context: TextContext;
  readonly colors: ColorContext;
  readonly frame: ResolvedFrame;
  /** `a:normAutofit/@fontScale`, in thousandths of a percent. */
  readonly fontScale: number;
}

/** Single spacing, in the thousandths of a percent `LineSpacing` holds. */
const DEFAULT_SPACING: LineSpacing = { kind: 'percent', value: 100000 };

/** No space at all, in the hundredths of a point `LineSpacing` holds. */
const NO_SPACING: LineSpacing = { kind: 'points', value: 0 };

/**
 * `a:lnSpc` and its siblings, as written.
 *
 * The value stays raw - thousandths of a percent, or hundredths of a point -
 * because `lineAdvance` is where the quantisation happens and doing it twice
 * rounds twice.
 */
function spacingOf(spacing: Spacing | undefined, fallback: LineSpacing): LineSpacing {
  if (spacing === undefined) return fallback;
  return { kind: spacing.kind === 'points' ? 'points' : 'percent', value: spacing.value };
}

/** A run's own fill, which is a colour or nothing a renderer can use here. */
function colorOf(fill: Fill | undefined, context: ColorContext): Rgba | null {
  return fill?.type === 'solid' ? resolveColor(fill.color, context) : null;
}

/**
 * The typeface a run asks for, theme reference followed.
 *
 * Only the Latin slot: splitting a run by script is `splitScriptRuns`, and it
 * happens at layout time where the characters are.
 */
function runOf(
  { context, colors, fontScale }: TextSource,
  paragraph: Paragraph,
  content: TextContent | undefined,
  text: string,
): ResolvedRun {
  const ask = <T>(pick: Parameters<typeof resolveRun<T>>[3]): T | undefined =>
    resolveRun(context, paragraph, content, pick)?.value;
  const sz = resolveSize(context, paragraph, content).value;
  return {
    text,
    font: {
      family: resolveLatinTypeface(context, paragraph, content).value,
      sz: effectiveFontSize(sz, fontScale) * 100,
      bold: ask((props) => props.b),
      italic: ask((props) => props.i),
      spc: ask((props) => props.spc),
      kern: ask((props) => props.kern),
    },
    color: colorOf(
      ask((props) => props.fill),
      colors,
    ),
    highlight: (() => {
      const highlight = ask((props) => props.highlight);
      return highlight === undefined ? null : resolveColor(highlight, colors);
    })(),
    underline: ask((props) => props.u),
    strike: ask((props) => props.strike),
    caps: ask((props) => props.cap),
    baseline: ask((props) => props.baseline) ?? 0,
    lang: ask((props) => props.lang),
    altLang: ask((props) => props.altLang),
  };
}

/** What the paragraph's own text draws in when nothing names a colour. */
const INK: Rgba = { r: 0, g: 0, b: 0, a: 1 };

/** Whether a content item puts anything in the text; PowerPoint drops a run with no character. */
const counts = (content: TextContent): boolean => content.kind === 'br' || content.text !== '';

/** Whether a paragraph holds a character or a break; without one it has no bullet and no number. */
const holdsAnything = (paragraph: Paragraph): boolean => paragraph.content.some(counts);

/** The bullet the cascade names for a paragraph, before numbering; null where nobody said. */
function bulletSpecOf(
  { context, colors, fontScale }: TextSource,
  paragraph: Paragraph,
): ResolvedBullet<Rgba> | null {
  const kind = resolveBulletKind(context, paragraph)?.value;
  if (kind === undefined || !holdsAnything(paragraph)) return null;
  const font = resolveBulletFont(context, paragraph)?.value;
  const color = resolveBulletColor(context, paragraph)?.value;
  const autoNum = resolveBulletAutoNum(context, paragraph)?.value;
  const size = resolveBulletSize(context, paragraph)?.value;
  return {
    kind,
    char: resolveBulletChar(context, paragraph)?.value,
    scheme: autoNum?.type,
    startAt: autoNum?.startAt,
    blip: resolveBulletBlip(context, paragraph)?.value,
    font: font?.kind === 'typeface' ? { kind: 'typeface', value: font.value.typeface } : font,
    size:
      size?.kind === 'points'
        ? { kind: 'points', value: effectiveFontSize(size.value, fontScale) * 100 }
        : size,
    color:
      color?.kind === 'color' ? { kind: 'color', value: resolveColor(color.value, colors) } : color,
  };
}

/**
 * What a paragraph's mark is written with: its `a:endParaRPr`, else its last character or break,
 * else whatever the mark before it was (T15).
 */
function markOf(paragraph: Paragraph, before: TextContent | undefined): TextContent | undefined {
  if (paragraph.endParaRPr !== undefined) {
    return { kind: 'run', props: paragraph.endParaRPr, text: '', node: paragraph.node };
  }
  return paragraph.content.filter(counts).at(-1) ?? before;
}

/** A paragraph's characters, divided at its breaks. */
function segmentsOf(
  source: TextSource,
  paragraph: Paragraph,
  mark: TextContent | undefined,
): readonly ResolvedSegment[] {
  const out: ResolvedSegment[] = [];
  let runs: ResolvedRun[] = [];
  for (const content of paragraph.content.filter(counts)) {
    if (content.kind === 'br') {
      out.push({ runs, mark: runOf(source, paragraph, content, '') });
      runs = [];
    } else runs.push(runOf(source, paragraph, content, content.text));
  }
  return [...out, { runs, mark: runOf(source, paragraph, mark, '') }];
}

function paragraphOf(
  source: TextSource,
  paragraph: Paragraph,
  mark: TextContent | undefined,
  bullet: ResolvedBullet<Rgba> | null,
  number: number | null,
): ResolvedParagraph {
  const { context } = source;
  const ask = <T>(pick: Parameters<typeof resolveParagraph<T>>[2]): T | undefined =>
    resolveParagraph(context, paragraph, pick)?.value;

  const segments = segmentsOf(source, paragraph, mark);
  // The bullet takes the first character's face, size and colour, a break's included (T5, T15).
  const opening = segments[0] as ResolvedSegment;
  const first = opening.runs[0] ?? opening.mark;
  const drawn =
    bullet === null
      ? null
      : drawableBullet(
          bullet,
          { typeface: first.font.family, sz: first.font.sz, color: first.color ?? INK },
          number ?? undefined,
        );

  return {
    level: paragraph.level,
    align: ask((props) => props.algn) ?? 'l',
    marginLeft: resolveMarginLeft(context, paragraph).value / EMU_PER_POINT,
    marginRight: (ask((props) => props.marR) ?? 0) / EMU_PER_POINT,
    indent: resolveIndent(context, paragraph).value / EMU_PER_POINT,
    lineSpacing: spacingOf(
      ask((props) => props.lnSpc),
      DEFAULT_SPACING,
    ),
    spaceBefore: spacingOf(
      ask((props) => props.spcBef),
      NO_SPACING,
    ),
    spaceAfter: spacingOf(
      ask((props) => props.spcAft),
      NO_SPACING,
    ),
    tailoring: {
      latinLnBrk: ask((props) => props.latinLnBrk),
      hangingPunct: ask((props) => props.hangingPunct),
    },
    segments,
    bullet: drawn === null || drawn.kind === 'none' ? null : drawn,
  };
}

/** A shape's own text, or `null` where its body has no paragraph to draw. */
export function resolveText(placed: Placed, defaultTextStyle?: ListStyle): ResolvedText | null {
  const { shape, sheet, colorContext: colors } = placed;
  const body = shape.text;
  if (body === undefined || body.paragraphs.length === 0) return null;

  const ask = <T>(pick: Parameters<typeof resolveBody<T>>[2]): T | undefined =>
    resolveBody(shape, sheet, pick)?.value;
  const rot = ask((props) => props.rot);
  const autofit = body.bodyPr?.autofit;
  const stored = storedScale(
    ...(autofit?.kind === 'normal' ? [autofit.fontScale, autofit.lnSpcReduction] : []),
  );
  const frame: ResolvedFrame = {
    anchor: resolveAnchor(shape, sheet)?.value ?? 't',
    anchorCtr: resolveAnchorCtr(shape, sheet)?.value ?? false,
    vertical: resolveVertical(shape, sheet)?.value ?? 'horz',
    wrap: resolveWrap(shape, sheet)?.value ?? 'square',
    insets: resolveInsets(shape, sheet),
    columns: resolveColumns(shape, sheet)?.value ?? 1,
    columnSpacing: (ask((props) => props.spcCol) ?? 0) / EMU_PER_POINT,
    rtlColumns: ask((props) => props.rtlCol) ?? false,
    bodyRotation: (rot ?? 0) / 60000,
    upright: ask((props) => props.upright) ?? false,
    vertOverflow: ask((props) => props.vertOverflow) ?? 'overflow',
    lnSpcReduction: stored.lnSpcReduction,
    spcFirstLastPara: ask((props) => props.spcFirstLastPara) ?? false,
  };
  if (!Number.isFinite(frame.bodyRotation)) {
    throw new RenderError(
      'RENDER_TEXT_FRAME',
      `a:bodyPr/@rot ${String(rot)} is not an angle`,
      String(rot),
    );
  }

  const context: TextContext = { sheet, shape, defaultTextStyle };
  return resolveSource({ body, context, colors, frame, fontScale: stored.fontScale });
}

/** Any body's text, once its frame is known. */
function resolveSource(source: TextSource): ResolvedText {
  const { body, frame } = source;
  const bullets = body.paragraphs.map((paragraph) => bulletSpecOf(source, paragraph));
  // Numbering is a property of a paragraph's place among those that hold something, so every
  // bullet is resolved before any paragraph is.
  const counted = body.paragraphs.flatMap((paragraph, index) =>
    holdsAnything(paragraph)
      ? [{ index, level: paragraph.level, bullet: bullets[index] ?? null }]
      : [],
  );
  const numbers = new Map(
    numberParagraphs(
      counted.map(({ level, bullet }) => ({
        level,
        scheme: bullet?.kind === 'autonum' ? (bullet.scheme ?? null) : null,
        startAt: bullet?.startAt ?? 1,
      })),
    ).map((number, i) => [counted[i]?.index, number]),
  );

  let mark: TextContent | undefined;
  return {
    frame,
    paragraphs: body.paragraphs.map((paragraph, index) => {
      mark = markOf(paragraph, mark);
      return paragraphOf(
        source,
        paragraph,
        mark,
        bullets[index] ?? null,
        numbers.get(index) ?? null,
      );
    }),
  };
}
