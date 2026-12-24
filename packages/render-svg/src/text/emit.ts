/**
 * A laid-out block as SVG: real `<text>` and `<tspan>`, never `foreignObject`, which taints a canvas
 * and which Safari drops inside an `<img>`.
 *
 * A line is one `<text>` and its pieces flow, since a `<tspan>` with an `x` of its own loses the kern
 * across a run boundary that PowerPoint keeps (T8). ADR 0034.
 */

import { toHexColor, type Rgba } from '@pptx-studio/paint';

import { element, text as textNode, type SvgElement, type SvgNode } from '../node.js';
import { EMU_PER_POINT } from '../transform.js';

import type { TextRule } from './decoration.js';
import type { TextBlock } from './layout.js';
import type { TextLine } from './lines.js';
import type { TextPiece, UprightGlyph } from './pieces.js';

/** `#rrggbb`, with alpha handed over separately as SVG wants it. */
function paint(color: Rgba | null): { fill: string; opacity: number | null } {
  if (color === null) return { fill: 'currentColor', opacity: null };
  return { fill: `#${toHexColor(color)}`, opacity: color.a >= 1 ? null : color.a };
}

/** The dash pattern a rule is painted with, in multiples of its thickness. */
const DASHES: Readonly<Record<string, readonly number[]>> = {
  dotted: [1, 2],
  dashed: [4, 3],
  longDashed: [8, 3],
  dotDash: [4, 3, 1, 3],
  dotDotDash: [1, 3, 1, 3, 4, 3],
};

function ruleNode(rule: TextRule, line: TextLine): SvgElement {
  const { fill, opacity } = paint(rule.color);
  const x = line.leftPt + rule.leftPt;
  const y = line.baselinePt + rule.topPt;
  const dash = DASHES[rule.pattern];
  if (dash === undefined && !rule.wavy) {
    return element('rect', {
      x,
      y,
      width: rule.widthPt,
      height: rule.thickness,
      fill,
      ...(opacity === null ? {} : { 'fill-opacity': opacity }),
    });
  }
  // A dash array needs a stroke and a wave a path, and either keeps the rule one element.
  const middle = y + rule.thickness / 2;
  return element('path', {
    d: rule.wavy
      ? wave(x, middle, rule.widthPt, rule.thickness)
      : `M${String(x)} ${String(middle)}h${String(rule.widthPt)}`,
    fill: 'none',
    stroke: fill,
    ...(opacity === null ? {} : { 'stroke-opacity': opacity }),
    'stroke-width': rule.thickness,
    ...(dash === undefined
      ? {}
      : { 'stroke-dasharray': dash.map((step) => step * rule.thickness).join(' ') }),
  });
}

/** A wave of one period per two thicknesses, which is what a wavy rule looks like. */
function wave(x: number, y: number, width: number, thickness: number): string {
  const step = thickness * 2;
  const parts = [`M${String(x)} ${String(y)}`];
  for (let at = 0; at + step <= width; at += step * 2) {
    parts.push(`q${String(step / 2)} ${String(-step)} ${String(step)} 0`);
    parts.push(`q${String(step / 2)} ${String(step)} ${String(step)} 0`);
  }
  return parts.join('');
}

/** What a piece looks like, wherever it goes. */
function pieceAttrs(piece: TextPiece): Record<string, string | number | null> {
  const { fill, opacity } = paint(piece.color);
  return {
    'font-family': piece.cssFamily,
    'font-size': piece.font.sz / 100,
    ...(piece.font.bold === true ? { 'font-weight': 'bold' } : {}),
    ...(piece.font.italic === true ? { 'font-style': 'italic' } : {}),
    ...(piece.letterSpacingPt === 0 ? {} : { 'letter-spacing': piece.letterSpacingPt }),
    ...(piece.wordSpacingPt === 0 ? {} : { 'word-spacing': piece.wordSpacingPt }),
    fill,
    ...(opacity === null ? {} : { 'fill-opacity': opacity }),
    // SVG has no attribute for this one.
    ...(piece.kerned ? {} : { style: 'font-kerning:none' }),
  };
}

/** One glyph placed alone, the line's own turn undone about its pen: a turn is per element. */
function uprightNode(line: TextLine, piece: TextPiece, glyph: UprightGlyph): SvgElement {
  const x = line.leftPt + glyph.alongPt;
  const y = line.topPt + glyph.acrossPt;
  return element(
    'text',
    {
      ...pieceAttrs(piece),
      x,
      y,
      transform: `rotate(-90 ${String(x)} ${String(y)})`,
      'xml:space': 'preserve',
    },
    [textNode(glyph.text)],
  );
}

/** A length too short for `num` to write, which only rounding makes. */
const isNothing = (lengthPt: number): boolean => Math.abs(lengthPt) < 0.0005;

/**
 * Pieces that flow in one `<text>` on their line's baseline, from where the first of them starts.
 *
 * Each moves the pen only where it does not start where the last one ended, or sits higher.
 */
function flowNode(line: TextLine, pieces: readonly [TextPiece, ...TextPiece[]]): SvgElement {
  const [{ leftPt }] = pieces;
  let penPt = leftPt;
  let risenPt = 0;
  const spans = pieces.map((piece) => {
    const dx = piece.leftPt - penPt;
    const dy = risenPt - piece.risePt;
    penPt = piece.leftPt + piece.widthPt;
    risenPt = piece.risePt;
    return element(
      'tspan',
      {
        ...pieceAttrs(piece),
        ...(isNothing(dx) ? {} : { dx }),
        ...(isNothing(dy) ? {} : { dy }),
        'xml:space': 'preserve',
      },
      [textNode(piece.text)],
    );
  });
  return element(
    'text',
    { x: line.leftPt + leftPt, y: line.baselinePt, 'xml:space': 'preserve' },
    spans,
  );
}

/** What is painted behind a line's text, in the block's own points. */
export function highlightNodes(line: TextLine): readonly SvgElement[] {
  return line.highlights.map((band) => {
    const { fill, opacity } = paint(band.color);
    return element('rect', {
      x: line.leftPt + band.leftPt,
      y: line.baselinePt + band.topPt,
      width: band.widthPt,
      height: band.heightPt,
      fill,
      ...(opacity === null ? {} : { 'fill-opacity': opacity }),
    });
  });
}

/** The underlines and strikethroughs drawn over a line's text, in the block's own points. */
export function ruleNodes(line: TextLine): readonly SvgElement[] {
  return line.rules.map((rule) => ruleNode(rule, line));
}

/** The nodes of one line, in the order they are painted. */
function lineNodes(line: TextLine): readonly SvgNode[] {
  const text = [line.pieces, line.bullet].flatMap((pieces) => {
    const [first, ...others] = pieces.filter(({ upright }) => upright.length === 0);
    return [
      ...pieces.flatMap((piece) => piece.upright.map((glyph) => uprightNode(line, piece, glyph))),
      ...(first === undefined ? [] : [flowNode(line, [first, ...others])]),
    ];
  });
  return [...highlightNodes(line), ...text, ...ruleNodes(line)];
}

/** What a piece says only where it is unusual, and would else take from the page it is inlined in. */
const USUAL_TEXT = {
  direction: 'ltr',
  'font-style': 'normal',
  'font-weight': 'normal',
  'letter-spacing': 0,
  'word-spacing': 0,
} as const;

/**
 * A block as one `<g>`, turned about the frame's centre and scaled to points.
 *
 * A sibling of the shape's own group, whose transform carries a mirror text never takes (T8).
 */
export function textNodes(
  block: TextBlock,
  frame: { x: number; y: number; cx: number; cy: number },
  attrs: Record<string, string | number | null> = {},
): readonly SvgNode[] {
  if (block.lines.length === 0) return [];
  const halfX = frame.cx / 2;
  const halfY = frame.cy / 2;
  const parts = [`translate(${String(frame.x + halfX)} ${String(frame.y + halfY)})`];
  if (block.turnDeg !== 0) parts.push(`rotate(${String(block.turnDeg)})`);
  parts.push(`translate(${String(-halfX)} ${String(-halfY)})`);
  parts.push(`scale(${String(EMU_PER_POINT)})`);
  return [
    element(
      'g',
      { ...attrs, ...USUAL_TEXT, transform: parts.join(' ') },
      block.lines.flatMap((line) => lineNodes(line)),
    ),
  ];
}
