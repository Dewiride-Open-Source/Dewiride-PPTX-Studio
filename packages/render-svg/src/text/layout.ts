/**
 * A resolved body into a turned, anchored block of lines: the one pass both renderers read.
 *
 * `flipH` does nothing to text and `flipV` turns the whole block 180 degrees about the frame's
 * centre, so glyphs are never mirrored. `corpus/ground-truth/text-rendering.json`, ADR 0034.
 */

import {
  blockOrigin,
  columnBox,
  contentBox,
  createCanvasMeasurer,
  createFaceBoxProbe,
  drawnLines,
  frameAxes,
  turnedInsets,
  type Box,
  type FaceBoxProbe,
  type FaceRules,
  type RunFont,
  type TextMeasurer,
  type VerticalText,
} from '@pptx-studio/text';

import { swapsExtents } from '../transform.js';

import { askedFamily, setText, STACKS_FROM_LEFT, type SetText, type TextLine } from './lines.js';
import type { ResolvedFrame, ResolvedText } from './resolve.js';

export interface TextBlock {
  /** Degrees clockwise about the frame centre, after every turn is composed. */
  readonly turnDeg: number;
  /** The rectangle the block was laid out in, in the shape's own space. */
  readonly boxPt: Box;
  readonly lines: readonly TextLine[];
}

/** What `layoutText` needs besides the resolved text. */
export interface LayoutTextOptions {
  /** The shape's own extent, in points. */
  readonly widthPt: number;
  readonly heightPt: number;
  /** `a:xfrm/@rot`, in degrees clockwise, as `Frame` already has it. */
  readonly rot: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
  readonly measurer?: TextMeasurer | undefined;
  readonly faceBox?: FaceBoxProbe | undefined;
  /** The rules for a typeface, so a caller decides what an unmeasured one gets. */
  readonly rulesFor: (typeface: string) => FaceRules;
  /** The CSS `font-family` a piece is drawn in; defaults to the run's own family, quoted. */
  readonly cssFamilyFor?: ((font: RunFont) => string) | undefined;
  /** This text already set in this column, where the caller needed its height first. */
  readonly set?: SetText | undefined;
}

/**
 * The quarter each direction turns the block, which is laid out horizontally in the frame's
 * extents swapped: clockwise sends its top edge to the right and its left to the top.
 */
const quarterOf = (vertical: VerticalText): 0 | 90 | 270 =>
  vertical === 'horz' ? 0 : vertical === 'vert270' ? 270 : 90;

function turn(value: number): number {
  return ((value % 360) + 360) % 360;
}

/**
 * The angle the block is drawn at, and the box it is laid out in.
 *
 * `@upright="1"` drops the shape's own turn, and swaps the box's extents where that turn snaps to
 * a quarter (T8).
 */
export function textTurn(
  frame: ResolvedFrame,
  options: Pick<LayoutTextOptions, 'widthPt' | 'heightPt' | 'rot' | 'flipH' | 'flipV'>,
): { turnDeg: number; boxPt: Box } {
  const shapeTurn = turn(options.rot + (options.flipV ? 180 : 0));
  const turnDeg = turn((frame.upright ? 0 : shapeTurn) + frame.bodyRotation);
  const swap = frame.upright && swapsExtents(shapeTurn);
  const widthPt = swap ? options.heightPt : options.widthPt;
  const heightPt = swap ? options.widthPt : options.heightPt;
  return {
    turnDeg,
    boxPt: {
      leftPt: (options.widthPt - widthPt) / 2,
      topPt: (options.heightPt - heightPt) / 2,
      widthPt,
      heightPt,
    },
  };
}

/** Lay a resolved body out inside a shape. */
export function layoutText(text: ResolvedText, options: LayoutTextOptions): TextBlock {
  const { frame } = text;
  const { turnDeg, boxPt } = textTurn(frame, options);
  const quarter = quarterOf(frame.vertical);
  const laidOut: Box =
    quarter === 0
      ? boxPt
      : {
          leftPt: boxPt.leftPt + (boxPt.widthPt - boxPt.heightPt) / 2,
          topPt: boxPt.topPt + (boxPt.heightPt - boxPt.widthPt) / 2,
          widthPt: boxPt.heightPt,
          heightPt: boxPt.widthPt,
        };
  const column = columnBox({
    content: contentBox(
      { widthPt: laidOut.widthPt, heightPt: laidOut.heightPt },
      turnedInsets(frame.insets, quarter),
    ),
    index: 0,
    numCol: frame.columns,
    spcColPt: frame.columnSpacing,
    rtlCol: frame.rtlColumns,
  });

  const { lines, heightPt } =
    options.set ??
    setText(text, column.widthPt, {
      measurer: options.measurer ?? createCanvasMeasurer(),
      faceBox: options.faceBox ?? createFaceBoxProbe(),
      rulesFor: options.rulesFor,
      cssFamilyFor: options.cssFamilyFor ?? askedFamily,
    });
  const kept = lines.slice(0, drawnLines(lines, column.heightPt, frame.vertOverflow).count);

  const backwards = STACKS_FROM_LEFT.has(frame.vertical);
  const origin = blockOrigin({
    content: column,
    axes: { ...frameAxes('horz'), anchorFrom: backwards ? 'bottom' : 'top' },
    anchor: frame.anchor,
    anchorCtr: frame.anchorCtr,
    blockAcrossPt: heightPt,
    blockAlongPt: Math.max(0, ...kept.map((line) => line.leftPt + line.widthPt)),
  });

  return {
    turnDeg: turn(turnDeg + quarter),
    boxPt: laidOut,
    lines: kept.map((line) => {
      const fromTop = backwards ? heightPt - line.topPt - line.heightPt : line.topPt;
      const topPt = fromTop + origin.topPt + laidOut.topPt;
      return {
        ...line,
        topPt,
        baselinePt: topPt + (line.baselinePt - line.topPt),
        leftPt: line.leftPt + origin.leftPt + laidOut.leftPt,
      };
    }),
  };
}
