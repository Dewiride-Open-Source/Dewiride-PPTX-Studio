/**
 * `@pptx-studio/render-svg` - a slide to SVG, as a node tree or as a string.
 *
 * Every rule here was measured against PowerPoint. The README lists them with their fixtures, and
 * the evidence is in ADR 0025 for shapes and ADRs 0034 and 0067 for text.
 */

export { RenderError, RENDER_ERROR_CODES, isRenderError, type RenderErrorCode } from './errors.js';

export {
  MAX_GROUP_DEPTH,
  flatten,
  inheritedSheets,
  layoutSheet,
  layoutSlide,
  type GeometrySource,
  type Placed,
} from './layout.js';

export {
  DEFAULT_UNIT,
  LOCUS_SAMPLES,
  PATH_COLORS,
  shapeOverlay,
  type OverlayGuide,
  type OverlayHandle,
  type OverlayOptions,
  type ShapeOverlay,
} from './overlay.js';

export {
  element,
  escapeXml,
  num,
  serializeSvg,
  text,
  type AttributeValue,
  type SvgElement,
  type SvgNode,
  type SvgText,
} from './node.js';

export {
  Defs,
  withEffects,
  fillAttributes,
  strokeAttributes,
  type Attrs,
  type StrokePaint,
} from './paint.js';

export { shapeNodes } from './shape.js';

export {
  approximateRules,
  createTextEngine,
  shapeTextNodes,
  textBlockOf,
  type TextEngine,
  type TextOptions,
} from './text/draw.js';

export { textNodes } from './text/emit.js';

export { layoutText, textTurn, type LayoutTextOptions, type TextBlock } from './text/layout.js';

export {
  SHIFT_SIZE_RATIO,
  SMALL_CAPS_RATIO,
  alignOffset,
  capStretches,
  setText,
  stretches,
  type LineTools,
  type PieceRule,
  type SetText,
  type TextLine,
  type TextPiece,
  type UprightGlyph,
} from './text/lines.js';

export {
  resolveSource,
  resolveText,
  type ResolvedFrame,
  type ResolvedParagraph,
  type ResolvedRun,
  type ResolvedSegment,
  type ResolvedText,
  type TextSource,
} from './text/resolve.js';

export {
  renderSlide,
  slideNode,
  type RenderOptions,
  type SlideRender,
  type SlideSize,
} from './slide.js';

/** The smallest device scale a slide is drawn at: what `fitZoom` floors to and the band clip reaches for. */
export { MIN_PX_PER_PT } from '@pptx-studio/paint';

export {
  ANGLE_UNITS_PER_DEGREE,
  EMU_PER_POINT,
  IDENTITY_FRAME,
  UNIT_CHILD_SPACE,
  childSpace,
  composeTurn,
  frameOf,
  framePoint,
  frameTransform,
  inverseFramePoint,
  placeChild,
  swapsExtents,
  turnVector,
  unionBox,
  type Box,
  type ChildSpace,
  type Frame,
  type Vec,
} from './transform.js';

export { blipPaint, type MediaImage, type MediaResolver } from './image/blip.js';
export { dataUri, imageSize } from './image/header.js';
export { mediaFromStore, type MediaStore } from './image/media.js';
