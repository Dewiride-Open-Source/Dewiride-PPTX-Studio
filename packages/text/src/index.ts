/**
 * `@pptx-studio/text` - measurement, lines, breaking, autofit, bullets, fields, frames and faces.
 *
 * Every rule here was measured against PowerPoint. The README lists them with their fixtures, and
 * the evidence is in `docs/adr/phase-3-text/`.
 */

export { TextError, type TextErrorCode } from './errors.js';

export {
  NATURAL_LINE_FACTOR,
  blockHeight,
  lineAdvance,
  lineTop,
  naturalLineHeight,
  quantisePercent,
  type LineSpacing,
} from './lines/line-model.js';

export {
  CENTRED_SPLIT,
  FACE_BOX_PX,
  baselineDrop,
  centredDrop,
  createFaceBoxProbe,
  lastLineHeight,
  naturalDescent,
  sharedSplit,
  type BaselineSplit,
  type FaceBox,
  type FaceBoxProbe,
} from './lines/baseline.js';

export {
  APPROXIMATE_FACE_RULES,
  MEASURED_FACE_RULES,
  faceRules,
  hasFaceRules,
  columnHighlightReach,
  highlightReach,
  strikeRules,
  underlineRules,
  type DrawnRule,
  type FaceRules,
  type HighlightReach,
  type RuleMetrics,
  type RulePattern,
  type RuledRun,
  type Strike,
  type Underline,
} from './runs/decoration.js';

export {
  BUILT_IN_KINSOKU,
  HANGING_PUNCTUATION,
  kinsokuInForce,
  type KinsokuSets,
} from './lines/kinsoku.js';

export {
  SOFT_HYPHEN,
  breakOpportunities,
  isEastAsian,
  toCodePoints,
  wrapText,
  type BreakOptions,
  type BreakTailoring,
  type LineBox,
  type RangeMeasurer,
  type WrapInput,
} from './lines/break.js';

export {
  AUTOFIT_LADDER,
  SHAPE_AUTOFIT_SLACK,
  autofitAdvance,
  effectiveFontSize,
  fitAutofit,
  paragraphSpace,
  requiredShapeHeight,
  storedScale,
  textBodyHeight,
  type AutofitRequest,
  type AutofitResult,
  type AutofitScale,
  type ParagraphBox,
} from './lines/autofit.js';

export {
  createCanvasMeasurer,
  createMeasuringContext,
  cssFamily,
  cssFont,
  cssLetterSpacing,
  kerningEnabled,
  type Advance,
  type MeasuringContext,
  type RunFont,
  type TextMeasurer,
} from './runs/measure.js';

export {
  ALPHABETS,
  AUTONUMBER_SCHEMES,
  START_AT_MAX,
  START_AT_MIN,
  UNMEASURED_SCHEMES,
  autonumberRule,
  autonumberTypeface,
  formatAutonumber,
  isAutonumberScheme,
  type Alphabet,
  type AutonumberRule,
  type AutonumberScheme,
} from './bullets/autonumber.js';

export {
  BLIP_BULLET_HEIGHT,
  SYMBOL_TYPEFACES,
  blipBulletWidth,
  bulletLayout,
  drawableBullet,
  isStartAtInRange,
  isSymbolTypeface,
  numberParagraphs,
  symbolBulletChar,
  type BulletColor,
  type BulletContext,
  type BulletFont,
  type BulletKind,
  type BulletLayout,
  type BulletSize,
  type DrawableBullet,
  type NumberedParagraph,
  type ResolvedBullet,
} from './bullets/bullets.js';

export {
  RESERVED_FIELD_TYPES,
  datePatternFor,
  formatDateTimeField,
  isReservedFieldType,
  renderDatePattern,
  renderField,
  type FieldRequest,
  type RenderedField,
  type ReservedFieldType,
} from './fields/fields.js';

export { FIELD_DATE_PATTERNS } from './fields/field-formats.gen.js';

export { holdsMarks, isThai, spreadsCharacters, type RunLanguages } from './runs/languages.js';

export {
  scriptSlotOf,
  splitScriptRuns,
  typefaceFor,
  type RunTypefaces,
  type ScriptRun,
  type ScriptSlot,
} from './runs/script-runs.js';

export {
  DEFAULT_INSETS,
  ELLIPSIS,
  MAX_COLUMNS,
  VERTICAL_AXES,
  anchorFraction,
  blockOrigin,
  columnBox,
  contentBox,
  drawnLines,
  emptyParagraphHeight,
  frameAxes,
  offsetAlong,
  stackedPen,
  turnedInsets,
  uprightPen,
  wordArtCell,
  type Anchor,
  type Box,
  type DrawnLines,
  type Edge,
  type FrameAxes,
  type Insets,
  type OverflowLine,
  type UprightPen,
  type VertOverflow,
  type VerticalText,
} from './frames/frame.js';

export {
  anchoredStack,
  createFontProbe,
  fontFingerprint,
  isFontAvailable,
  metricsAgree,
  ANCHORS,
  FINGERPRINT_PX,
  FINGERPRINT_TEXT,
  type FontProbe,
} from './fonts/presence.js';

export {
  fontStack,
  substituteFor,
  verifySubstitute,
  LAST_RESORT_FAMILIES,
  LAST_RESORT_GENERIC,
  POWERPOINT_LAST_RESORT,
  SUBSTITUTES,
  type Substitute,
} from './fonts/substitute.js';

export { fontReport, substitutedFonts, type FontFinding, type FontStatus } from './fonts/report.js';
