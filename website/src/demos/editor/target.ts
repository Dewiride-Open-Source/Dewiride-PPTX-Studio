/** What a gesture is aimed at, a shape or one cell of a table, and how it looks now. */

import {
  colorContextOf,
  resolveAnchor,
  resolveAnchorCtr,
  resolveBackgroundColor,
  resolveBulletKind,
  resolveIndent,
  resolveLatinTypeface,
  resolveMarginLeft,
  resolveOnSheet,
  resolveParagraph,
  resolveRun,
  resolveSize,
  resolveSolidFill,
  tableCellFill,
  tableTextLayer,
  themeOf,
  themedFill,
  type ParaProps,
  type Paragraph,
  type RunProps,
  type Shape,
  type Sheet,
  type Spacing,
  type TextBody,
  type TextContent,
  type TextContext,
} from '@pptx-studio/model';
import { resolveColor, toHexColor, type Rgba } from '@pptx-studio/paint';
import {
  childSpace,
  inverseFramePoint,
  tableCellAt,
  type Frame,
  type Placed,
  type PlacedCell,
  type TextEngine,
  type Vec,
} from '@pptx-studio/render-svg';

import type { CellPlace } from './edits/cell.ts';

/** Where an edit goes: a shape by its id on the slide, or one cell of it when it is a table. */
export interface Place {
  readonly id: number;
  readonly cell: CellPlace | null;
}

/** A place as it is drawn. */
export interface Target {
  readonly placed: Placed;
  readonly cell: PlacedCell | null;
}

const sameCell = (a: CellPlace | null, b: CellPlace | null): boolean =>
  a === b || (a?.row === b?.row && a?.col === b?.col);

export const samePlace = (a: Place | null, b: Place | null): boolean =>
  a === b || (a !== null && b !== null && a.id === b.id && sameCell(a.cell, b.cell));

export const placeOf = ({ placed, cell }: Target): Place => ({
  id: placed.shape.cNvPrId,
  cell: cell === null ? null : { row: cell.row, col: cell.col },
});

/** A place on a sheet's own drawing. Where its cell is gone it is the table's. */
export function targetAt(
  placed: readonly Placed[],
  sheet: Sheet,
  { id, cell }: Place,
): Target | null {
  const found = placed.find((one) => one.shape.cNvPrId === id && one.sheet === sheet);
  if (found === undefined) return null;
  const there = found.table?.cells.find((one) => sameCell(one, cell)) ?? null;
  return { placed: found, cell: cell === null ? null : there };
}

export const cellName = ({ row, col }: CellPlace, table: string): string =>
  `row ${String(row + 1)}, column ${String(col + 1)} of ${table}`;

export const shapeName = ({ name, cNvPrId }: Shape): string =>
  name === '' ? `shape #${String(cNvPrId)}` : name;

export const nameOf = ({ placed: { shape }, cell }: Target): string =>
  cell === null ? shapeName(shape) : cellName(cell, shapeName(shape));

/**
 * A step on the slide in the coordinates a shape's position is written in: those of the group it is
 * in, less that group's turn, mirror and scale. `placed` is the slide's shapes, its groups with them.
 */
export function stepWithin(placed: readonly Placed[], one: Placed, dx: number, dy: number): Vec {
  const group = placed.find(({ children }) => children.includes(one));
  if (group?.shape.xfrm === undefined) return { x: dx, y: dy };
  const from = inverseFramePoint(group.frame, { x: 0, y: 0 });
  const to = inverseFramePoint(group.frame, { x: dx, y: dy });
  const { sx, sy } = childSpace(group.frame, group.shape.xfrm);
  // In a group of no width nothing shows how far along it a child goes.
  return { x: (to.x - from.x) / (sx || 1), y: (to.y - from.y) / (sy || 1) };
}

/* -------------------------------------------------------------------------- */
/* cells                                                                      */
/* -------------------------------------------------------------------------- */

/** A cell's box on the slide, in EMU. */
export const cellFrame = ({ frame }: Placed, { box }: PlacedCell): Frame => ({
  ...box,
  x: frame.x + box.x,
  y: frame.y + box.y,
  rot: 0,
  flipH: false,
  flipV: false,
});

/** The cell of a table under a point of the slide, in EMU. */
export const cellUnder = ({ table, frame }: Placed, x: number, y: number): PlacedCell | null =>
  table === null ? null : tableCellAt(table, { x: x - frame.x, y: y - frame.y });

/** The cell a table is read to after another, or before it. */
export function cellAfter({ placed, cell }: Target, step: 1 | -1): PlacedCell | null {
  const read = placed.table?.cells ?? [];
  return read[read.findIndex((one) => one === cell) + step] ?? null;
}

/** The cell beside another as drawn, which in a right-to-left table is the next one to the left. */
export function cellBeside({ placed, cell }: Target, dx: number, dy: number): PlacedCell | null {
  if (cell === null) return null;
  const { x, y, cx, cy } = cellFrame(placed, cell);
  const along = (at: number, size: number, step: number): number =>
    step === 0 ? at + 1 : step < 0 ? at - 1 : at + size + 1;
  return cellUnder(placed, along(x, cx, dx), along(y, cy, dy));
}

/* -------------------------------------------------------------------------- */
/* text                                                                       */
/* -------------------------------------------------------------------------- */

export const textOf = ({ placed, cell }: Target): TextBody | undefined =>
  cell === null ? placed.shape.text : cell.cell?.text;

/**
 * Why a target takes no text, or nothing. A cell takes some whether or not the file gave it any.
 */
export function textRefused(target: Target): string | null {
  if (target.cell !== null || textOf(target) !== undefined) return null;
  return target.placed.table === null ? 'This shape holds no text' : 'Pick a cell to type in it';
}

function contextOf({ placed, cell }: Target, engine: TextEngine): TextContext {
  const { shape, sheet, table } = placed;
  const context = { sheet, shape, defaultTextStyle: engine.defaultTextStyle };
  if (cell === null || table === null) return context;
  const layer = tableTextLayer(table.table, table.style, table.grid, cell.row, cell.col);
  return { ...context, cell: { lstStyle: cell.cell?.text?.lstStyle, layer } };
}

/** A target's first paragraph, and what typing at its start would look like. */
function openingOf(target: Target): { readonly paragraph: Paragraph; readonly run: TextContent } {
  const { node } = target.placed.shape;
  const blank = { props: undefined, level: 0, content: [], endParaRPr: undefined, node };
  const paragraph = textOf(target)?.paragraphs[0] ?? blank;
  const mark: TextContent = { kind: 'run', props: paragraph.endParaRPr, text: '', node };
  const run = paragraph.content.find((one) => one.kind !== 'br' && one.text !== '');
  return { paragraph, run: run ?? mark };
}

const hexOf = (rgba: Rgba): string => `#${toHexColor(rgba)}`;

/** The colour a target's text starts in, when that is one solid colour. */
export function textColourOf(target: Target, engine: TextEngine): string | null {
  const { paragraph, run } = openingOf(target);
  const fill = resolveRun(contextOf(target, engine), paragraph, run, (props) => props.fill)?.value;
  return fill?.type === 'solid' ? hexOf(resolveOnSheet(fill.color, target.placed.sheet)) : null;
}

/** How text looks in the text box: a face, a size in points and a colour. */
export interface TextLook {
  readonly fontFamily: string;
  readonly fontSize: number;
  readonly fontWeight: string;
  readonly fontStyle: string;
  readonly fill: string;
}

/**
 * The look a blank target's text will have, in a colour the slide behind it can take if it has
 * none.
 */
export function resolvedLook(target: Target, engine: TextEngine): TextLook {
  const { paragraph, run } = openingOf(target);
  const context = contextOf(target, engine);
  const on = (pick: (props: RunProps) => boolean | undefined): boolean =>
    resolveRun(context, paragraph, run, pick)?.value === true;
  const font = {
    family: resolveLatinTypeface(context, paragraph, run).value,
    sz: resolveSize(context, paragraph, run).value,
  };
  const behind = resolveBackgroundColor(target.placed.sheet);
  const light = behind === null || 0.2126 * behind.r + 0.7152 * behind.g + 0.0722 * behind.b > 0.55;
  return {
    fontFamily: engine.cssFamilyFor(font),
    fontSize: font.sz / 100,
    fontWeight: on((props) => props.b) ? 'bold' : 'normal',
    fontStyle: on((props) => props.i) ? 'italic' : 'normal',
    fill: textColourOf(target, engine) ?? (light ? '#111111' : '#FFFFFF'),
  };
}

/** How a paragraph is set in the text box: the style of its `<div>`, a point to a pixel. */
type ParagraphLook = Partial<
  Record<'textAlign' | 'marginLeft' | 'textIndent' | 'lineHeight' | 'paddingTop', string>
>;

/** Where a target's text is set in its box. */
export interface TextSetting {
  readonly anchor: 't' | 'ctr' | 'b';
  /** `@anchorCtr`: the text as wide as its widest line, in the middle of the column. */
  readonly centred: boolean;
  readonly paragraphs: readonly ParagraphLook[];
}

const EMU_PER_POINT = 12700;
const ALIGN: Partial<Record<string, string>> = {
  ctr: 'center',
  r: 'right',
  just: 'justify',
  justLow: 'justify',
  dist: 'justify',
  thaiDist: 'justify',
};

/** A spacing as CSS. A share is of a line, which is 1.2 times the size of its text (ADR 0067). */
const lengthOf = ({ kind, value }: Spacing): string =>
  kind === 'points' ? `${String(value / 100)}px` : `${String((1.2 * value) / 100000)}em`;

function paragraphLook(context: TextContext, paragraph: Paragraph, first: boolean): ParagraphLook {
  const ask = <T>(pick: (props: ParaProps) => T | undefined): T | undefined =>
    resolveParagraph(context, paragraph, pick)?.value;
  const bullet = resolveBulletKind(context, paragraph)?.value ?? 'none';
  const indent = resolveIndent(context, paragraph).value;
  const px = (emu: number): string => `${String(emu / EMU_PER_POINT)}px`;
  return {
    textAlign: ALIGN[ask(({ algn }) => algn) ?? 'l'] ?? 'left',
    marginLeft: px(resolveMarginLeft(context, paragraph).value),
    // What hangs to the left of a bulleted paragraph is its bullet, which the box does not show.
    textIndent: px(bullet === 'none' ? indent : Math.max(0, indent)),
    lineHeight: lengthOf(ask(({ lnSpc }) => lnSpc) ?? { kind: 'percent', value: 100000 }),
    paddingTop: first
      ? '0px'
      : lengthOf(ask(({ spcBef }) => spcBef) ?? { kind: 'points', value: 0 }),
  };
}

export function settingOf(target: Target, engine: TextEngine): TextSetting {
  const { placed, cell } = target;
  const props = cell?.cell?.props;
  const [anchor, centred] =
    cell === null
      ? [
          resolveAnchor(placed.shape, placed.sheet)?.value,
          resolveAnchorCtr(placed.shape, placed.sheet)?.value,
        ]
      : [props?.anchor, props?.anchorCtr];
  const context = contextOf(target, engine);
  const paragraphs = textOf(target)?.paragraphs ?? [openingOf(target).paragraph];
  return {
    // PowerPoint sets a justified cell's text from the bottom (C10).
    anchor: anchor === undefined || anchor === 't' ? 't' : anchor === 'ctr' ? 'ctr' : 'b',
    centred: centred ?? false,
    paragraphs: paragraphs.map((one, i) => paragraphLook(context, one, i === 0)),
  };
}

/* -------------------------------------------------------------------------- */
/* fill                                                                       */
/* -------------------------------------------------------------------------- */

const FILL_REFUSED: Partial<Record<string, string>> = {
  pic: 'A picture keeps its image',
  grpSp: 'A group has no colour of its own; colour the shapes inside it',
  graphicFrame: 'Charts and diagrams are preserved as they are',
  contentPart: 'Ink is preserved as it is',
};

/** Why a target takes no fill, or nothing. */
export function fillRefused({ placed, cell }: Target): string | null {
  if (cell !== null) return null;
  if (placed.table !== null) return 'Pick a cell to fill it';
  return FILL_REFUSED[placed.shape.kind] ?? null;
}

/** The colour a target is filled in, when that is one solid colour. */
export function fillOf({ placed, cell }: Target): string | null {
  const { shape, sheet, table, colorContext } = placed;
  if (cell === null || table === null) {
    const solid = resolveSolidFill(shape, sheet);
    return solid === null ? null : hexOf(solid);
  }
  const found = tableCellFill(table.table, table.style, table.grid, cell.row, cell.col);
  if (found === null) return null;
  const { fill, phClr } = themedFill(found.value, themeOf(sheet), colorContext);
  if (fill?.type !== 'solid') return null;
  return hexOf(
    resolveColor(fill.color, phClr === null ? colorContext : colorContextOf(sheet, phClr)),
  );
}
