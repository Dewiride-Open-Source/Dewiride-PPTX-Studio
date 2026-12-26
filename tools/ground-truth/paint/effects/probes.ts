/**
 * Experiment C16 - what an effect is an effect of, what of a shape lies over it, and in which turn
 * several are painted.
 *
 * Every drawing is laid out plain and under each effect, and `analyse.ts` reads the rectangle in which
 * its ink is seen, or the red alone where a shadow or a fill is what is asked about.
 */

export const EMU_PER_POINT = 12700;

export type Point = readonly [x: number, y: number];

export type Question =
  /** Where a hard shadow is, outside its shape and in it. */
  | 'thrown'
  | 'inner'
  /** Where a blur that does not grow is cut. */
  | 'kept'
  /** How far a glow, a blur that grows and a soft edge reach. */
  | 'glow'
  | 'grown'
  | 'soft'
  /** Whether the lines of a shape are over every fill of it. */
  | 'order'
  /** Whether a soft edge leaves what is inside as it is. */
  | 'rim'
  /** How a glow and a soft edge move an edge that is not upright. */
  | 'round'
  /** What the later of two effects is an effect of. */
  | 'turn'
  /** What a glow takes for the shape where a soft edge or a blur went before it. */
  | 'lit'
  /** How strong an inner shadow is along a row. */
  | 'row'
  /** How strong an effect of a shape that can be seen through is. */
  | 'through'
  /** Whether an effect that reaches nowhere is painted beneath such a shape. */
  | 'nowhere';

/** How far to the right a shadow is thrown, in points: clear of every drawing and its glow. */
export const THROWN = 140;
/** The radius of a soft inner shadow and of a blur, and of a soft edge, in points. */
export const MIST = 12;
export const RIM = 8;

/** An effect that moves the edge of what it is of: the radius it does so by, in points, and out or in. */
export interface Move {
  readonly radius: number;
  readonly isOut: boolean;
}
/** Every effect of the kind by its name. A glow moves its edge by half of the radius it declares. */
export const MOVES: Readonly<Record<string, Move>> = {
  slight: { radius: 4, isOut: false },
  soft: { radius: RIM, isOut: false },
  deep: { radius: 12, isOut: false },
  narrow: { radius: 4, isOut: true },
  glow: { radius: 8, isOut: true },
  broad: { radius: 12, isOut: true },
};

const emu = (points: number): string => String(Math.round(points * EMU_PER_POINT));
const solid = (color: string, alpha = 1): string =>
  `<a:solidFill>${rgb(color, alpha)}</a:solidFill>`;
const rgb = (color: string, alpha = 1): string =>
  alpha === 1
    ? `<a:srgbClr val="${color}"/>`
    : `<a:srgbClr val="${color}"><a:alpha val="${String(alpha * 100000)}"/></a:srgbClr>`;
const [BLACK, RED] = [solid('000000'), solid('FF0000')];

/** An inner shadow: how far it is and which way, in points and degrees clockwise from the right. */
export interface Inner {
  readonly depth: number;
  readonly way: 0 | 90 | 180 | 270;
  readonly blur: number;
  readonly alpha: number;
}

export const INNER: Readonly<Record<string, Inner>> = {
  right: { depth: 16, way: 0, blur: 0, alpha: 1 },
  down: { depth: 16, way: 90, blur: 0, alpha: 1 },
  left: { depth: 16, way: 180, blur: 0, alpha: 1 },
  up: { depth: 16, way: 270, blur: 0, alpha: 1 },
  shallow: { depth: 6, way: 90, blur: 0, alpha: 1 },
  tint: { depth: 16, way: 0, blur: 0, alpha: 0.5 },
  mist: { depth: 16, way: 0, blur: MIST, alpha: 1 },
  haze: { depth: 16, way: 0, blur: MIST, alpha: 0.5 },
};
const WAYS = ['right', 'down', 'left', 'up', 'shallow'] as const;

const innerXml = ({ depth, way, blur, alpha }: Inner): string =>
  `<a:innerShdw blurRad="${emu(blur)}" dist="${emu(depth)}" dir="${String(way * 60000)}">` +
  `${rgb('FF0000', alpha)}</a:innerShdw>`;

const moveXml = ({ radius, isOut }: Move, color = 'FF0000'): string =>
  isOut
    ? `<a:glow rad="${emu(2 * radius)}">${rgb(color)}</a:glow>`
    : `<a:softEdge rad="${emu(radius)}"/>`;
/** The markup of the effects that move an edge one way, by their names. */
const movesXml = (isOut: boolean): Readonly<Record<string, string>> => {
  const alike = Object.entries(MOVES).filter(([, move]) => move.isOut === isOut);
  return Object.fromEntries(alike.map(([name, move]) => [name, moveXml(move)]));
};

/** Every effect by its name, in the order an `a:effectLst` has to list them in. */
const EFFECTS: Readonly<Record<string, string>> = {
  kept: `<a:blur rad="${emu(MIST)}" grow="0"/>`,
  grown: `<a:blur rad="${emu(MIST)}" grow="1"/>`,
  ...movesXml(true),
  blue: moveXml({ radius: 8, isOut: true }, '0000FF'),
  nought: moveXml({ radius: 0, isOut: true }),
  unsaid: `<a:glow>${rgb('FF0000')}</a:glow>`,
  ...Object.fromEntries(Object.entries(INNER).map(([name, inner]) => [name, innerXml(inner)])),
  thrown: `<a:outerShdw blurRad="0" dist="${emu(THROWN)}" dir="0" algn="ctr">${rgb('FF0000')}</a:outerShdw>`,
  beneath: `<a:outerShdw blurRad="0" dist="0" dir="0" algn="ctr">${rgb('FF0000')}</a:outerShdw>`,
  ...movesXml(false),
};

const line = (width: number, more = '', attrs = '', fill = BLACK): string =>
  `<a:ln w="${emu(width)}"${attrs}>${fill}${more}</a:ln>`;
const preset = (name: string, adjusted = ''): string =>
  `<a:prstGeom prst="${name}"><a:avLst>${adjusted}</a:avLst></a:prstGeom>`;
const guide = (name: string, value: number): string =>
  `<a:gd name="${name}" fmla="val ${String(value)}"/>`;

/** The relationships a slide has to a black image and to one whose left half is red. */
export const IMAGE_RELS = { black: 'rId2', half: 'rId3' } as const;

/** One path of a drawing: the box from its left side or from its middle on, with a line or none. */
export interface PathOf {
  readonly from: 'left' | 'middle';
  readonly isLined: boolean;
}

/** What is drawn, by its markup at a place under an effect list, in black or its fills in red. */
export interface Drawing {
  /** Points. */
  readonly size: Point;
  readonly xml: (id: number, at: Point, effects: string, isRed: boolean) => string;
  /** How far into its box its lines hide what is filled, or `null` where nothing is filled. */
  readonly hidden: number | null;
  /** The color and the opacity it is filled with. */
  readonly fill: readonly [color: string, alpha: number];
  /** Whether it is one picture to an effect, its lines with its fills. */
  readonly isWhole?: true;
  /** The paths it is made of, in file order, where there are several. */
  readonly paths?: readonly PathOf[];
  /** Whether a point is in it, in points from its corner, where its edge is not upright. */
  readonly isIn?: (x: number, y: number) => boolean;
}

const SIZE: Point = [80, 60];
const placed = (tag: string, [x, y]: Point, [w, h]: Point): string =>
  `<${tag}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></${tag}>`;

interface Shaped {
  readonly size?: Point;
  readonly fill?: Drawing['fill'] | null;
  readonly hidden?: number;
  readonly paths?: readonly PathOf[];
}

const shape = (geometry: string, outline: string, more: Shaped = {}): Drawing => {
  const { size = SIZE, fill = ['000000', 1], hidden = 0, paths } = more;
  return {
    size,
    hidden: fill === null ? null : hidden,
    fill: fill ?? ['000000', 0],
    ...(paths === undefined ? {} : { paths }),
    xml: (id, at, effects, isRed) =>
      `<p:sp><p:nvSpPr><p:cNvPr id="${String(id)}" name="shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr>${placed('a:xfrm', at, size)}${geometry}` +
      `${fill === null ? '<a:noFill/>' : isRed ? RED : solid(...fill)}${outline}${effects}</p:spPr></p:sp>`,
  };
};

/** The width of the line of a drawing of several paths, in points. */
export const PATH_LINE = 6;

const pathXml = ({ from, isLined }: PathOf): string => {
  const left = from === 'left' ? 0 : 1;
  const to = (x: number, y: number): string => `<a:pt x="${String(x)}" y="${String(y)}"/>`;
  const sides = [to(2, 0), to(2, 1), to(left, 1)].map((pt) => `<a:lnTo>${pt}</a:lnTo>`).join('');
  return (
    `<a:path w="2" h="1" stroke="${isLined ? '1' : '0'}"><a:moveTo>${to(left, 0)}</a:moveTo>` +
    `${sides}<a:close/></a:path>`
  );
};

const LINED: PathOf = { from: 'left', isLined: true };
const BARE: PathOf = { from: 'left', isLined: false };
const RIGHT: PathOf = { from: 'middle', isLined: true };
const BARE_RIGHT: PathOf = { from: 'middle', isLined: false };

const made = (hidden: number, ...paths: readonly PathOf[]): Drawing =>
  shape(
    '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>' +
      `<a:pathLst>${paths.map(pathXml).join('')}</a:pathLst></a:custGeom>`,
    line(PATH_LINE),
    { hidden, paths },
  );

const picture: Drawing = {
  size: SIZE,
  hidden: 0,
  fill: ['000000', 1],
  xml: (id, at, effects, isRed) =>
    `<p:pic><p:nvPicPr><p:cNvPr id="${String(id)}" name="picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
    `<p:blipFill><a:blip r:embed="${IMAGE_RELS[isRed ? 'half' : 'black']}"/><a:stretch><a:fillRect/>` +
    `</a:stretch></p:blipFill><p:spPr>${placed('a:xfrm', at, SIZE)}${preset('rect')}${line(10)}` +
    `${effects}</p:spPr></p:pic>`,
};

const table: Drawing = {
  size: SIZE,
  hidden: 0,
  fill: ['000000', 1],
  isWhole: true,
  xml: (id, at, effects, isRed) => {
    const [width, height] = SIZE;
    const sides = ['L', 'R', 'T', 'B']
      .map((side) => line(12).replaceAll('a:ln', `a:ln${side}`))
      .join('');
    const cell =
      '<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US" sz="800"/></a:p>' +
      `</a:txBody><a:tcPr marT="0" marB="0">${sides}${isRed ? RED : BLACK}</a:tcPr></a:tc>`;
    const row = `<a:tr h="${emu(height / 2)}">${cell.repeat(2)}</a:tr>`;
    return (
      `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${String(id)}" name="table"/>` +
      `<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${placed('p:xfrm', at, SIZE)}<a:graphic>` +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>' +
      `<a:tblPr>${effects}</a:tblPr><a:tblGrid>${`<a:gridCol w="${emu(width / 2)}"/>`.repeat(2)}` +
      `</a:tblGrid>${row.repeat(2)}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
    );
  },
};

const MITRE = '<a:miter lim="800000"/>';
const head = (end: 'headEnd' | 'tailEnd', type: string): string =>
  `<a:${end} type="${type}" w="lg" len="lg"/>`;
const LEVEL: Shaped = { size: [SIZE[0], 0], fill: null };
const NO_LINE = '<a:ln><a:noFill/></a:ln>';
const RECT = preset('rect');

/** What has a level or an upright side wherever it reaches furthest. */
const SQUARE = {
  box: shape(RECT, NO_LINE),
  pen: shape(RECT, line(20), { hidden: 10 }),
  inset: shape(RECT, line(20, '', ' algn="in"'), { hidden: 20 }),
  picture,
  table,
};

/** What is made of several paths, of which a later one lies over an earlier one's line. */
const LAYERED = {
  halves: made(3, LINED, RIGHT),
  covered: made(3, LINED, BARE),
  crossed: made(3, RIGHT, BARE),
  partly: made(3, LINED, BARE_RIGHT),
  thrice: made(3, LINED, RIGHT, BARE),
};

/** What is filled or lined with something that shows what is beneath, or not filled at all. */
const SHEER = {
  veiled: shape(RECT, line(20, '', '', solid('000000', 0.5))),
  faint: shape(RECT, line(20), { hidden: 10, fill: ['000000', 0.5] }),
  hollow: shape(RECT, line(20), { fill: null }),
  bar: shape(preset('line'), line(40), LEVEL),
};

/** What is filled and has no line, for its colors to be read along a row. */
const PLAIN = {
  box: SQUARE.box,
  gilt: shape(RECT, NO_LINE, { fill: ['FFC000', 1] }),
  sheer: shape(RECT, NO_LINE, { fill: ['0000FF', 0.5] }),
};

/** What can be seen through. */
const CLEAR = {
  sheer: PLAIN.sheer,
  pale: shape(RECT, NO_LINE, { fill: ['0000FF', 0.2] }),
  faint: SHEER.faint,
};
/** What can hardly be seen at all: three shades of 255. */
const FILM = { film: shape(RECT, NO_LINE, { fill: ['0000FF', 0.01] }) };

const REACHING = {
  mitred: shape(preset('triangle'), line(10, MITRE)),
  bevelled: shape(preset('triangle'), line(10, '<a:bevel/>')),
  tail: shape(preset('wedgeRectCallout', guide('adj1', -90000) + guide('adj2', 70000)), line(2)),
  heads: shape(
    preset('line'),
    line(6, head('headEnd', 'triangle') + head('tailEnd', 'oval')),
    LEVEL,
  ),
  arrows: shape(
    preset('line'),
    line(8, head('headEnd', 'arrow') + head('tailEnd', 'arrow')),
    LEVEL,
  ),
  square: shape(preset('line'), line(12, '', ' cap="sq"'), LEVEL),
};

/** A shape with no line and an edge that is not upright, by how far its points are from its middle, of 1. */
const curved = (name: string, isIn: (across: number, down: number) => boolean): Drawing => {
  const size: Point = [120, 80];
  const [across, down] = [size[0] / 2, size[1] / 2];
  return {
    ...shape(preset(name), NO_LINE, { size }),
    isIn: (x, y) => isIn((x - across) / across, (y - down) / down),
  };
};

const ROUND = {
  gem: curved('diamond', (x, y) => Math.abs(x) + Math.abs(y) <= 1),
  peak: curved('triangle', (x, y) => y <= 1 && Math.abs(x) <= (1 + y) / 2),
  oval: curved('ellipse', (x, y) => x * x + y * y <= 1),
  /** A line of half a point, which is one row of pixels beneath its middle (C13, `thin`). */
  hair: {
    ...shape(preset('line'), line(0.5), { size: [120, 0], fill: null }),
    isIn: (x: number, y: number) => x >= 0 && x <= 120 && y >= 0 && y <= 0.5,
  },
};

const INKED = { ...SQUARE, ...LAYERED, ...SHEER, ...REACHING };
export const DRAWINGS: Readonly<Record<string, Drawing>> = {
  ...INKED,
  ...PLAIN,
  ...CLEAR,
  ...FILM,
  ...ROUND,
};

export interface Probe {
  readonly drawing: string;
  /** `null` for a drawing alone, which others are held against. */
  readonly asks: Question | null;
  /** The effects it is under, by their names. */
  readonly under: readonly string[];
  /** Whether its fills are red, and are what is looked for. */
  readonly isRed?: true;
  /** Whether PowerPoint cuts it to more than is painted, which no rule here says. */
  readonly isWider?: true;
}

/** What PowerPoint takes to be larger than it is painted where it cuts a blur to it. */
const WIDER: readonly string[] = ['inset', 'table', 'heads', 'arrows', 'square', 'bar'];
const { box: _box, ...EDGED } = SQUARE;
/** What an inner shadow is seen in, and as broad a strip of it as a blur is told by. */
const { inset: _inset, ...PAIRED } = SQUARE;
const { pen: _pen, ...BROAD } = PAIRED;
/** What a blur that does not grow is cut to the paint of. */
const { table: _table, ...CUT } = PAIRED;

const asked = (asks: Question | null, drawings: object, ...under: string[]): Probe[] =>
  Object.keys(drawings).map((drawing) => ({ drawing, asks, under }));
const red = (probe: Probe): Probe => ({ ...probe, isRed: true });

export const PROBES: readonly Probe[] = [
  ...asked(null, INKED),
  ...asked('thrown', INKED, 'thrown'),
  ...WAYS.flatMap((way) => asked('inner', { ...SQUARE, ...LAYERED, ...SHEER }, way)),
  ...asked('kept', INKED, 'kept').map((probe) =>
    WIDER.includes(probe.drawing) ? { ...probe, isWider: true as const } : probe,
  ),
  // How far a glow or a blur is seen to reach from a point is not how far it is from a side.
  ...asked('glow', SQUARE, 'glow'),
  ...asked('grown', SQUARE, 'grown'),
  ...asked('soft', SQUARE, 'soft'),
  ...asked('order', LAYERED).map(red),
  ...asked(null, EDGED).map(red),
  ...asked('rim', EDGED, 'soft').map(red),
  ...asked('turn', PAIRED, 'right', 'soft'),
  ...asked('turn', BROAD, 'right', 'grown'),
  ...asked('turn', PAIRED, 'soft', 'grown'),
  ...asked('turn', PAIRED, 'soft', 'thrown'),
  ...asked('turn', PAIRED, 'grown', 'thrown'),
  ...asked('turn', CUT, 'kept', 'thrown'),
  ...asked('turn', PAIRED, 'blue', 'thrown'),
  ...Object.keys(MOVES).flatMap((name) => asked('round', ROUND, name)),
  ...asked('lit', PAIRED, 'soft', 'glow'),
  ...asked('lit', PAIRED, 'grown', 'glow'),
  ...asked('lit', CUT, 'kept', 'glow'),
  ...['right', 'tint', 'mist', 'haze'].flatMap((name) => asked('row', PLAIN, name)),
  ...['soft', 'glow', 'thrown'].flatMap((name) => asked('through', CLEAR, name)),
  ...asked('through', FILM, 'glow'),
  ...['nought', 'unsaid', 'beneath'].flatMap((name) => asked('nowhere', CLEAR, name)),
];

export const idOf = ({ drawing, asks, under, isRed }: Probe): string => {
  const isOfColors = asks === 'row' || asks === 'through' || asks === 'nowhere';
  return [drawing, ...under, ...(isRed ? ['red'] : []), ...(isOfColors ? [asks] : [])].join('-');
};

/** A probe's markup with its corner at `at`, in points. */
export function probeXml({ drawing, under, isRed }: Probe, id: number, at: Point): string {
  for (const name of under) if (!(name in EFFECTS)) throw new Error(`no effect ${name}`);
  const listed = Object.entries(EFFECTS).filter(([name]) => under.includes(name));
  const effects = listed.map(([, xml]) => xml).join('');
  const drawn = DRAWINGS[drawing];
  if (drawn === undefined) throw new Error(`no drawing ${drawing}`);
  return drawn.xml(id, at, effects && `<a:effectLst>${effects}</a:effectLst>`, isRed === true);
}

export interface PlacedProbe {
  readonly probe: Probe;
  readonly at: Point;
}

/** The room of a probe, in points, and where in it the drawing's corner is. */
export const ROOM: Point = [320, 180];
export const CORNER: Point = [60, 50];
const [ACROSS, DOWN] = [3, 3];

/** The probes nine to a slide, each in a room of its own. */
export function slidesOf(probes: readonly Probe[]): readonly (readonly PlacedProbe[])[] {
  const each = ACROSS * DOWN;
  return Array.from({ length: Math.ceil(probes.length / each) }, (_, slide) =>
    probes.slice(slide * each, (slide + 1) * each).map((probe, i) => ({
      probe,
      at: [
        (i % ACROSS) * ROOM[0] + CORNER[0],
        Math.floor(i / ACROSS) * ROOM[1] + CORNER[1],
      ] as const,
    })),
  );
}
