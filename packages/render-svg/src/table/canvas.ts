/**
 * What one table is drawn on: where it is placed, what its references resolve against, and its
 * pixels.
 */

import { colorContextOf, themeOf } from '@pptx-studio/model';
import type { ColorContext, Rgba } from '@pptx-studio/paint';

import type { Placed } from '../layout.js';
import type { Defs } from '../paint.js';

import type { TableTheme } from './borders.js';
import type { PixelGrid } from './pixels.js';

export interface Canvas extends TableTheme {
  readonly placed: Placed;
  readonly defs: Defs;
  /** `null` at a scale nobody has named. */
  readonly grid: PixelGrid | null;
}

export function canvasOf(placed: Placed, defs: Defs): Canvas {
  const { sheet, frame, colorContext: colors } = placed;
  const grid = defs.pixel === null ? null : { pixel: defs.pixel, corner: frame };
  return { theme: themeOf(sheet), colors, placed, defs, grid };
}

/** The colours a style's reference into the theme gives what it names. */
export const contextOf = ({ placed, colors }: Canvas, phClr: Rgba | null): ColorContext =>
  phClr === null ? colors : colorContextOf(placed.sheet, phClr);
