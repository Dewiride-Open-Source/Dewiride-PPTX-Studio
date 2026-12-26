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

import { setText, STACKS_FROM_LEFT, type SetText, type TextLine } from './lines.js';
import { askedFamily } from './pieces.js';
import type { ResolvedFrame, ResolvedText } from './resolve.js';

/**
 * Where a body's lines go: how they are turned, the box they are laid out in, and their column in
 * it.
 */
export interface TextRoom {
  /** Degrees clockwise about the frame centre, after every turn is composed. */
  readonly turnDeg: number;
  /** The rectangle they are laid out in, in the shape's own space. */
  readonly boxPt: Box;
  /** What the insets leave of that rectangle, from its corner; the first column of several. */
  readonly columnPt: Box;
}

/** A body laid out: its lines, in the shape's own space, and the room they were given. */
export interface TextBlock extends TextRoom {
  readonly lines: readonly TextLine[];
}

/** What a body is laid out inside: a shape's own extent, in points, and how it is turned. */
export interface TextExtent {
  readonly widthPt: number;
  readonly heightPt: number;
  /** `a:xfrm/@rot`, in degrees clockwise, as `Frame` already has it. */
  readonly rot: number;
  readonly flipH: boolean;
  readonly flipV: boolean;
}

/** What `layoutText` needs besides the resolved text. */
export interface LayoutTextOptions extends TextExtent {
  readonly measurer?: TextMeasurer | undefined;
  readonly faceBox?: FaceBoxProbe | undefined;
  /** The rules for a typeface, so a caller decides what an unmeasured one gets. */
  readonly rulesFor: (typeface: string) => FaceRules;
  /** The CSS `font-family` a piece is drawn in; defaults to the run's own family, quoted. */
  readonly cssFamilyFor?: ((font: RunFont) => string) | undefined;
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
  options: TextExtent,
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

/** The room a frame gives its text. A level column is as wide whatever the frame's height. */
export function textRoom(frame: ResolvedFrame, extent: TextExtent): TextRoom {
  const { turnDeg, boxPt } = textTurn(frame, extent);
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
  return {
    turnDeg: turn(turnDeg + quarter),
    boxPt: laidOut,
    columnPt: columnBox({
      content: contentBox(
        { widthPt: laidOut.widthPt, heightPt: laidOut.heightPt },
        turnedInsets(frame.insets, quarter),
      ),
      index: 0,
      numCol: frame.columns,
      spcColPt: frame.columnSpacing,
      rtlCol: frame.rtlColumns,
    }),
  };
}

/** Anchor lines already set to a room's column. */
export function anchorText(
  { frame, paragraphs }: ResolvedText,
  { lines, heightPt, edgesPt: [fromPt, toPt] }: SetText,
  { turnDeg, boxPt, columnPt }: TextRoom,
): TextBlock {
  const kept = lines.slice(0, drawnLines(lines, columnPt.heightPt, frame.vertOverflow).count);

  const backwards = STACKS_FROM_LEFT.has(frame.vertical);
  const origin = blockOrigin({
    content: columnPt,
    axes: { ...frameAxes('horz'), anchorFrom: backwards ? 'bottom' : 'top' },
    anchor: frame.anchor,
    // A body centred throughout is centred as one, whatever `@anchorCtr` says (T15).
    anchorCtr: frame.anchorCtr || paragraphs.every(({ align }) => align === 'ctr'),
    blockAcrossPt: heightPt,
    blockAlongPt: fromPt + toPt,
  });

  return {
    turnDeg,
    boxPt,
    columnPt,
    lines: kept.map((line) => {
      const fromTop = backwards ? heightPt - line.topPt - line.heightPt : line.topPt;
      const topPt = fromTop + origin.topPt + boxPt.topPt;
      return {
        ...line,
        topPt,
        baselinePt: topPt + (line.baselinePt - line.topPt),
        leftPt: line.leftPt + origin.leftPt + boxPt.leftPt,
      };
    }),
  };
}

/** Lay a resolved body out inside a shape. */
export function layoutText(text: ResolvedText, options: LayoutTextOptions): TextBlock {
  const room = textRoom(text.frame, options);
  const set = setText(text, room.columnPt.widthPt, {
    measurer: options.measurer ?? createCanvasMeasurer(),
    faceBox: options.faceBox ?? createFaceBoxProbe(),
    rulesFor: options.rulesFor,
    cssFamilyFor: options.cssFamilyFor ?? askedFamily,
  });
  return anchorText(text, set, room);
}
