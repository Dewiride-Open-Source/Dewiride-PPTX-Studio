/**
 * The renderer against what PowerPoint did (C6): each probe's group chain goes through `placeChild`, and
 * must come to the frame PowerPoint reported. The wrong models are asserted to be wrong.
 */

import { presetNames } from '@pptx-studio/geometry';
import { parseSheet, parseTheme, type Sheet, type Shape, type Xfrm } from '@pptx-studio/model';
import { effectFilter, filterRegion, type BlipEffect, type Color } from '@pptx-studio/paint';
import { parseXmlString } from '@pptx-studio/xml';
import { describe, expect, it } from 'vitest';

import fixture from '../../../corpus/ground-truth/transforms.json' with { type: 'json' };
import pictures from '../../../corpus/ground-truth/pictures.json' with { type: 'json' };
import snap from '../../../corpus/ground-truth/snap.json' with { type: 'json' };
import zoom from '../../../corpus/ground-truth/zoom.json' with { type: 'json' };

import { layoutSheet, layoutSlide, inheritedSheets, flatten, type Placed } from './layout.js';
import { RenderError } from './errors.js';
import { blipPaint } from './image/blip.js';
import { Defs } from './paint.js';
import { num, serializeSvg } from './node.js';
import { renderSlide, slideNode } from './slide.js';
import { numbers } from './testing/figures.js';
import { rasterOf, type Raster } from './testing/raster.js';
import { inverseFramePoint } from './transform.js';
import {
  UNIT_CHILD_SPACE,
  childSpace,
  composeTurn,
  frameOf,
  frameTransform,
  inverseFrameTransform,
  placeChild,
  swapsExtents,
  type ChildSpace,
  type Frame,
} from './transform.js';

/* -------------------------------------------------------------------------- */
/* the fixture, in this package's own terms                                   */
/* -------------------------------------------------------------------------- */

interface FixtureRect {
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
}

interface FixtureFrame {
  readonly rect: FixtureRect;
  readonly child: FixtureRect;
  readonly rot?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  readonly noChildTransform?: boolean;
}

const DEGREE = 60000;

/**
 * The probes are in points and this package works in EMU.
 *
 * Everything in the transform is linear and every scale is a ratio, so the two
 * agree exactly at any unit - which is worth using rather than multiplying
 * through, because a unit conversion inside a test is one more thing that can be
 * wrong in the same direction as the code it checks.
 */
function toXfrm(rect: FixtureRect, turn: Partial<FixtureFrame>, child: FixtureRect | null): Xfrm {
  return {
    x: rect.x,
    y: rect.y,
    cx: rect.w,
    cy: rect.h,
    rot: Math.round((turn.rot ?? 0) * DEGREE),
    flipH: turn.flipH ?? false,
    flipV: turn.flipV ?? false,
    child: child === null ? null : { x: child.x, y: child.y, cx: child.w, cy: child.h },
  };
}

const ROOT: Frame = { x: 0, y: 0, cx: 0, cy: 0, rot: 0, flipH: false, flipV: false };

/** Walk a probe's chain the way the renderer walks a group tree: downwards. */
function composeProbe(probe: {
  chain: readonly FixtureFrame[];
  leaf: FixtureRect;
  leafRot: number;
  leafFlipH: boolean;
  leafFlipV: boolean;
}): Frame {
  let frame = ROOT;
  let space: ChildSpace = UNIT_CHILD_SPACE;
  for (const link of probe.chain) {
    const xfrm = toXfrm(link.rect, link, link.noChildTransform === true ? null : link.child);
    frame = placeChild(frame, space, frameOf(xfrm));
    space = childSpace(frame, xfrm);
  }
  const leaf = toXfrm(
    probe.leaf,
    { rot: probe.leafRot, flipH: probe.leafFlipH, flipV: probe.leafFlipV },
    null,
  );
  return placeChild(frame, space, frameOf(leaf));
}

const PROBES = fixture.probes as unknown as readonly (Parameters<typeof composeProbe>[0] & {
  id: string;
  deck: string;
  kind: string;
  fromRepairedDeck: boolean;
  reading: {
    frame: { x: number; y: number; w: number; h: number };
    rotation: number;
    flipH: boolean;
    flipV: boolean;
    lineWeight: number | null;
  };
})[];

/** Everything but the shear deck, whose extents are a separate finding. */
const PLACED = PROBES.filter(
  (p) => !p.fromRepairedDeck && p.deck !== 'shear' && p.id !== 't-shear',
);

function close(a: number, b: number, tol = 0.01): boolean {
  return Math.abs(a - b) < tol;
}

/* -------------------------------------------------------------------------- */

describe('the child coordinate map, re-derived', () => {
  it('places every probe where PowerPoint put it', () => {
    const misses: string[] = [];
    for (const probe of PLACED) {
      const frame = composeProbe(probe);
      const want = probe.reading.frame;
      if (
        !close(frame.x, want.x) ||
        !close(frame.y, want.y) ||
        !close(frame.cx, want.w) ||
        !close(frame.cy, want.h)
      ) {
        misses.push(
          `${probe.id}: got ${String(frame.x)},${String(frame.y)},${String(frame.cx)},${String(frame.cy)}` +
            ` want ${String(want.x)},${String(want.y)},${String(want.w)},${String(want.h)}`,
        );
      }
    }
    expect(misses).toEqual([]);
    // The fixture's own scoring agrees, and says how many cases that is.
    expect(fixture.findings.childMap.winner).toBe('reference');
    expect(PLACED.length).toBeGreaterThanOrEqual(46);
  });

  it('refutes the model that drops the scale factor, which is right three times in four', () => {
    let wrong = 0;
    for (const probe of PLACED) {
      // The classic group bug: honour `chOff` and ignore `ext/chExt`.
      let frame = ROOT;
      for (const link of probe.chain) {
        const xfrm = toXfrm(link.rect, link, link.child);
        frame = placeChild(frame, UNIT_CHILD_SPACE, frameOf(xfrm));
      }
      const leaf = toXfrm(
        probe.leaf,
        { rot: probe.leafRot, flipH: probe.leafFlipH, flipV: probe.leafFlipV },
        null,
      );
      const got = placeChild(frame, UNIT_CHILD_SPACE, frameOf(leaf));
      if (!close(got.x, probe.reading.frame.x) || !close(got.cx, probe.reading.frame.w)) wrong += 1;
    }
    expect(wrong).toBeGreaterThan(0);
    const scored = fixture.findings.childMap.scores.find((s) => s.model === 'noScale');
    expect(scored?.right).toBeLessThan(scored?.of ?? 0);
  });

  it('reads a chExt of zero as no scaling, and an ext of zero as zero', () => {
    const zero = PROBES.find((p) => p.id === 'h-chext-zero-x');
    expect(zero).toBeDefined();
    expect(composeProbe(zero!).cx).toBeCloseTo(zero!.reading.frame.w, 6);

    const collapsed = PROBES.find((p) => p.id === 'h-ext-zero-x');
    expect(collapsed).toBeDefined();
    // The group has no width, so neither does the child. The two zeros are not
    // the same zero and this is the one that really means it.
    expect(collapsed!.reading.frame.w).toBe(0);
    expect(composeProbe(collapsed!).cx).toBe(0);
  });

  it('treats a group with no chOff or chExt as an origin at zero, not at off', () => {
    const probe = PROBES.find((p) => p.id === 'h-no-chxfrm');
    expect(probe).toBeDefined();
    const frame = composeProbe(probe!);
    expect(frame.x).toBeCloseTo(probe!.reading.frame.x, 6);
    // And the reading is not what `chOff = off` would give, which is the leaf's
    // own coordinate unchanged.
    expect(probe!.reading.frame.x).not.toBe(probe!.leaf.x);
  });
});

/* -------------------------------------------------------------------------- */

/** A turn as a 2x2, so two spellings of the same transform compare equal. */
function matrixOf(turn: { rot: number; flipH: boolean; flipV: boolean }): number[] {
  const radians = (turn.rot * Math.PI) / 180;
  const cos = Math.cos(radians);
  const sin = Math.sin(radians);
  const fx = turn.flipH ? -1 : 1;
  const fy = turn.flipV ? -1 : 1;
  return [cos * fx, sin * fx, -sin * fy, cos * fy];
}

/** The fixture spells the composed angle `rotation`; this package spells it `rot`. */
function readingTurn(reading: { rotation: number; flipH: boolean; flipV: boolean }): {
  rot: number;
  flipH: boolean;
  flipV: boolean;
} {
  return { rot: reading.rotation, flipH: reading.flipH, flipV: reading.flipV };
}

function sameMatrix(a: readonly number[], b: readonly number[]): boolean {
  return a.every((value, i) => Math.abs(value - (b[i] ?? 0)) < 1e-6);
}

describe('the orientation composition, re-derived', () => {
  const turns = PROBES.filter(
    (p) => !p.fromRepairedDeck && p.kind === 'turn' && p.deck !== 'shear' && p.id !== 't-shear',
  );

  it('composes every turn the way PowerPoint reported it', () => {
    expect(turns.length).toBeGreaterThanOrEqual(13);
    for (const probe of turns) {
      const frame = composeProbe(probe);
      expect(
        sameMatrix(matrixOf(frame), matrixOf(readingTurn(probe.reading))),
        `${probe.id}: ${String(frame.rot)} H${String(frame.flipH)} V${String(frame.flipV)}` +
          ` vs ${String(probe.reading.rotation)} H${String(probe.reading.flipH)} V${String(probe.reading.flipV)}`,
      ).toBe(true);
    }
  });

  it('refutes summing the angles, which is right on nine of the thirteen', () => {
    const wrong = turns.filter((probe) => {
      let rot = probe.leafRot;
      let flipH = probe.leafFlipH;
      let flipV = probe.leafFlipV;
      for (const link of probe.chain) {
        rot += link.rot ?? 0;
        if (link.flipH === true) flipH = !flipH;
        if (link.flipV === true) flipV = !flipV;
      }
      return !sameMatrix(matrixOf({ rot, flipH, flipV }), matrixOf(readingTurn(probe.reading)));
    });
    expect(wrong.length).toBeGreaterThan(0);
    expect(wrong.map((p) => p.id)).toContain('t-gfliph-crot');
  });

  it('subtracts the inner angle under a group that mirrors one axis', () => {
    // The whole finding in one line: `X R(b) = R(-b) X`.
    expect(
      composeTurn({ rot: 0, flipH: true, flipV: false }, { rot: 40, flipH: false, flipV: false }),
    ).toEqual({ rot: 320, flipH: true, flipV: false });
    // Two mirrors are a half turn, which commutes, so the angle survives.
    expect(
      composeTurn({ rot: 0, flipH: true, flipV: true }, { rot: 40, flipH: false, flipV: false }),
    ).toEqual({ rot: 40, flipH: true, flipV: true });
  });
});

/* -------------------------------------------------------------------------- */

describe('a rotated child in a non-uniformly scaled group', () => {
  const cases = fixture.findings.shear.cases;

  it('swaps the two scale factors at exactly the angles PowerPoint does', () => {
    expect(cases.length).toBeGreaterThanOrEqual(18);
    for (const one of cases) {
      expect(swapsExtents(one.rot), `${one.id} at ${String(one.rot)} degrees`).toBe(one.swapped);
    }
  });

  it('rounds the quadrant up at both 45 and 135, which no sin/cos test does', () => {
    expect(swapsExtents(44)).toBe(false);
    expect(swapsExtents(45)).toBe(true);
    expect(swapsExtents(134)).toBe(true);
    expect(swapsExtents(135)).toBe(false);
    expect(fixture.findings.shear.swapRule.winner).toBe('quadrantRoundHalfUp');
  });

  it('reproduces the frame PowerPoint reported for every shear case', () => {
    for (const one of cases) {
      const probe = PROBES.find((p) => p.id === one.id);
      expect(probe, one.id).toBeDefined();
      const frame = composeProbe(probe!);
      expect(frame.cx, `${one.id} width`).toBeCloseTo(one.reported.w, 4);
      expect(frame.cy, `${one.id} height`).toBeCloseTo(one.reported.h, 4);
      expect(frame.x, `${one.id} x`).toBeCloseTo(one.reported.x, 4);
      expect(frame.y, `${one.id} y`).toBeCloseTo(one.reported.y, 4);
    }
  });

  it('keeps the centre where a plain scaling would put it', () => {
    expect(fixture.findings.shear.centreAlwaysAgrees).toBe(true);
    expect(fixture.findings.shear.rotationAlwaysKept).toBe(true);
  });
});

/* -------------------------------------------------------------------------- */

describe('frameTransform', () => {
  it('puts the mirror inside the rotation', () => {
    const transform = frameTransform({
      x: 100,
      y: 200,
      cx: 40,
      cy: 20,
      rot: 30,
      flipH: true,
      flipV: false,
    });
    // Right to left: to the origin, mirror, rotate, out to the slide.
    expect(transform).toBe('translate(120 210) rotate(30) scale(-1 1) translate(-20 -10)');
  });

  it('says nothing at all about a shape that needs no transform', () => {
    expect(frameTransform({ x: 0, y: 0, cx: 0, cy: 0, rot: 0, flipH: false, flipV: false })).toBe(
      '',
    );
  });

  it('is undone by its inverse, however a shape is turned and mirrored', () => {
    const [no, yes] = [false, true];
    for (const rot of [0, 30, 90, 217]) {
      for (const [flipH, flipV] of [
        [no, no],
        [yes, no],
        [no, yes],
        [yes, yes],
      ] as const) {
        const frame = { x: 1273175, y: 765175, cx: 2032000, cy: 1270000, rot, flipH, flipV };
        const both = document.createElementNS('http://www.w3.org/2000/svg', 'g');
        both.setAttribute('transform', `${frameTransform(frame)} ${inverseFrameTransform(frame)}`);
        const at = both.transform.baseVal.consolidate()?.matrix;
        const parts = [at?.a, at?.b, at?.c, at?.d, at?.e, at?.f];
        [1, 0, 0, 1, 0, 0].forEach((one, i) =>
          expect(parts[i], `${String(rot)} ${String(i)}`).toBeCloseTo(one, 2),
        );
      }
    }
    const at = (x: number, y: number): string =>
      inverseFrameTransform({ x, y, cx: 40, cy: 20, rot: 0, flipH: no, flipV: no });
    expect([at(100, 0), at(0, 200), at(0, 0)]).toEqual([
      'translate(-100 0)',
      'translate(0 -200)',
      '',
    ]);
  });
});

/* -------------------------------------------------------------------------- */
/* sheets, built by hand                                                      */
/* -------------------------------------------------------------------------- */

const NS =
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
  ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
  ' xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"';

const SP_TREE_HEAD =
  '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>' +
  '<p:grpSpPr/>';

const CLR_MAP =
  '<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2"' +
  ' accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6"' +
  ' hlink="hlink" folHlink="folHlink"/>';

let nextId = 100;

interface SpecOptions {
  readonly rect?: { x: number; y: number; cx: number; cy: number };
  readonly rot?: number;
  readonly flipH?: boolean;
  readonly flipV?: boolean;
  readonly fill?: string;
  readonly line?: string;
  readonly prst?: string;
  readonly ph?: string;
  readonly name?: string;
  /** State no geometry at all, which is how a placeholder inherits one. */
  readonly noGeom?: boolean;
  readonly hidden?: boolean;
}

function sp(options: SpecOptions = {}): string {
  const id = nextId++;
  const rect = options.rect;
  const turn =
    (options.rot === undefined ? '' : ` rot="${String(Math.round(options.rot * DEGREE))}"`) +
    (options.flipH === true ? ' flipH="1"' : '') +
    (options.flipV === true ? ' flipV="1"' : '');
  const xfrm =
    rect === undefined
      ? ''
      : `<a:xfrm${turn}><a:off x="${String(rect.x)}" y="${String(rect.y)}"/>` +
        `<a:ext cx="${String(rect.cx)}" cy="${String(rect.cy)}"/></a:xfrm>`;
  return (
    '<p:sp><p:nvSpPr>' +
    `<p:cNvPr id="${String(id)}" name="${options.name ?? `s${String(id)}`}"${options.hidden === true ? ' hidden="1"' : ''}/><p:cNvSpPr/>` +
    `<p:nvPr>${options.ph === undefined ? '' : `<p:ph ${options.ph}/>`}</p:nvPr>` +
    '</p:nvSpPr><p:spPr>' +
    xfrm +
    (options.noGeom === true
      ? ''
      : `<a:prstGeom prst="${options.prst ?? 'rect'}"><a:avLst/></a:prstGeom>`) +
    (options.fill ?? '') +
    (options.line ?? '') +
    '</p:spPr></p:sp>'
  );
}

/** An image of one pixel for a picture, so that it is a color and not a gap. */
const onePixel = (encoded: string) => (): { bytes: Uint8Array; contentType: string } => ({
  bytes: Uint8Array.from(atob(encoded), (c) => c.charCodeAt(0)),
  contentType: 'image/png',
});
const WHITE = onePixel(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8//8/AwAI/AL+hc2rNAAAAABJRU5ErkJggg==',
);
const RED = onePixel(
  'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8DwHwAFBQIAX8jx0gAAAABJRU5ErkJggg==',
);

function grp(
  frame: { x: number; y: number; cx: number; cy: number },
  child: { x: number; y: number; cx: number; cy: number },
  children: readonly string[],
  options: { rot?: number; flipH?: boolean; fill?: string; name?: string; hidden?: boolean } = {},
): string {
  const id = nextId++;
  const turn =
    (options.rot === undefined ? '' : ` rot="${String(Math.round(options.rot * DEGREE))}"`) +
    (options.flipH === true ? ' flipH="1"' : '');
  return (
    '<p:grpSp><p:nvGrpSpPr>' +
    `<p:cNvPr id="${String(id)}" name="${options.name ?? `g${String(id)}`}"${options.hidden === true ? ' hidden="1"' : ''}/><p:cNvGrpSpPr/><p:nvPr/>` +
    '</p:nvGrpSpPr><p:grpSpPr>' +
    `<a:xfrm${turn}><a:off x="${String(frame.x)}" y="${String(frame.y)}"/>` +
    `<a:ext cx="${String(frame.cx)}" cy="${String(frame.cy)}"/>` +
    `<a:chOff x="${String(child.x)}" y="${String(child.y)}"/>` +
    `<a:chExt cx="${String(child.cx)}" cy="${String(child.cy)}"/></a:xfrm>` +
    (options.fill ?? '') +
    '</p:grpSpPr>' +
    children.join('') +
    '</p:grpSp>'
  );
}

const THEME_XML =
  '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="T">' +
  '<a:themeElements><a:clrScheme name="T">' +
  '<a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>' +
  '<a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2>' +
  '<a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2>' +
  '<a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4>' +
  '<a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6>' +
  '<a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink>' +
  '</a:clrScheme><a:fontScheme name="T"><a:majorFont><a:latin typeface="Calibri Light"/></a:majorFont>' +
  '<a:minorFont><a:latin typeface="Calibri"/></a:minorFont></a:fontScheme>' +
  '<a:fmtScheme name="T"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
  '</a:fillStyleLst><a:lnStyleLst><a:ln w="6350"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill>' +
  '</a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>' +
  '<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>' +
  '</a:fmtScheme></a:themeElements></a:theme>';

interface SheetOptions {
  readonly shapes?: readonly string[];
  readonly showMasterSp?: boolean;
  readonly bg?: string;
}

function buildChain(
  slide: SheetOptions = {},
  layout: SheetOptions = {},
  master: SheetOptions = {},
): { slide: Sheet; layout: Sheet; master: Sheet } {
  const body = (kind: 'slide' | 'layout' | 'master', options: SheetOptions): string => {
    const tag = kind === 'slide' ? 'p:sld' : kind === 'layout' ? 'p:sldLayout' : 'p:sldMaster';
    const attrs =
      (options.showMasterSp === false ? ' showMasterSp="0"' : '') +
      (kind === 'layout' ? ' type="obj"' : '');
    const tail = kind === 'master' ? CLR_MAP : '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>';
    return (
      `<${tag} ${NS}${attrs}><p:cSld name="${kind}">${options.bg ?? ''}${SP_TREE_HEAD}` +
      `${(options.shapes ?? []).join('')}</p:spTree></p:cSld>${tail}</${tag}>`
    );
  };
  const parsed = (kind: 'slide' | 'layout' | 'master', options: SheetOptions) =>
    parseSheet(parseXmlString(body(kind, options)).root, `/ppt/${kind}.xml`);

  const theme = parseTheme(parseXmlString(THEME_XML).root, '/ppt/theme/theme1.xml');
  const masterSheet: Sheet = {
    ...parsed('master', master),
    parent: null,
    theme,
    tableStyles: new Map(),
  };
  const layoutSheet_: Sheet = {
    ...parsed('layout', layout),
    parent: masterSheet,
    theme: null,
    tableStyles: new Map(),
  };
  const slideSheet: Sheet = {
    ...parsed('slide', slide),
    parent: layoutSheet_,
    theme: null,
    tableStyles: new Map(),
  };
  return { slide: slideSheet, layout: layoutSheet_, master: masterSheet };
}

/** The coordinates of the corners of each subpath of a `<path>` tag. */
const outlinesOf = (tag: string): number[][] =>
  (/ d="([^"]*)"/.exec(tag)?.[1] ?? '').split(/(?=M)/).map(numbers);

/** The corners of a box so much larger every way, clockwise from its top left. */
const outsetBox = (cx: number, cy: number, out: number): number[] => [
  -out,
  -out,
  cx + out,
  -out,
  cx + out,
  cy + out,
  -out,
  cy + out,
];

const SOLID = (hex: string): string => `<a:solidFill><a:srgbClr val="${hex}"/></a:solidFill>`;
const SIZE = { cx: 12192000, cy: 6858000 };

/* -------------------------------------------------------------------------- */

describe('layout', () => {
  it('places a group child through the child coordinate system', () => {
    const { slide } = buildChain({
      shapes: [
        grp({ x: 100, y: 100, cx: 800, cy: 400 }, { x: 100, y: 100, cx: 400, cy: 200 }, [
          sp({ rect: { x: 150, y: 120, cx: 80, cy: 40 }, name: 'leaf' }),
        ]),
      ],
    });
    const leaf = flatten(layoutSheet(slide, null)).find((p) => p.shape.name === 'leaf');
    expect(leaf).toBeDefined();
    // The same arithmetic as probe `m-scale2`, which PowerPoint answered
    // 200,140,160,80.
    expect(leaf!.frame).toMatchObject({ x: 200, y: 140, cx: 160, cy: 80 });
  });

  it('never paints a group fill', () => {
    const { slide } = buildChain({
      shapes: [
        grp(
          { x: 0, y: 0, cx: 100, cy: 100 },
          { x: 0, y: 0, cx: 100, cy: 100 },
          [sp({ rect: { x: 10, y: 10, cx: 20, cy: 20 }, name: 'leaf' })],
          { fill: SOLID('FF0000'), name: 'group' },
        ),
      ],
    });
    const group = layoutSheet(slide, null)[0]!;
    expect(group.shape.kind).toBe('grpSp');
    expect(group.fill).toBeNull();
    // But it is still there to be asked for.
    expect(group.appearance.fill).not.toBeNull();
  });

  it('lays a grpFill over the group content bounds, not the group rectangle', () => {
    const { slide } = buildChain({
      shapes: [
        grp(
          { x: 100, y: 100, cx: 600, cy: 300 },
          { x: 100, y: 100, cx: 600, cy: 300 },
          [
            sp({ rect: { x: 150, y: 180, cx: 100, cy: 140 }, fill: '<a:grpFill/>', name: 'left' }),
            sp({ rect: { x: 550, y: 180, cx: 100, cy: 140 }, fill: '<a:grpFill/>', name: 'right' }),
          ],
          { fill: SOLID('FF0000') },
        ),
      ],
    });
    const placed = flatten(layoutSheet(slide, null));
    const left = placed.find((p) => p.shape.name === 'left')!;
    // The measured span for exactly this arrangement was 150..650 - the two
    // children's own bounds - against a group that declares 100..700.
    const check = fixture.findings.groupFill.spanChecks.find((c) => c.probe === 'f-gradient')!;
    expect(check.matchesContent).toBe(true);
    expect(check.matchesDeclared).toBe(false);
    expect(left.fillBox.x).toBe(check.contentBounds.x0);
    expect(left.fillBox.x + left.fillBox.cx).toBe(check.contentBounds.x1);
    expect(left.fill).not.toBeNull();
    expect(left.fill?.type).toBe('solid');
  });

  it('leaves out a hidden member, and what a hidden group holds, and lays the fill over the rest', () => {
    const declared = { x: 100, y: 100, cx: 600, cy: 300 };
    const beside = { x: 600, y: 180, cx: 100, cy: 140 };
    const hiddenMembers = [
      sp({ rect: beside, name: 'hidden', hidden: true }),
      grp(beside, beside, [sp({ rect: beside, name: 'in a hidden group' })], { hidden: true }),
    ];
    hiddenMembers.forEach((hidden, at) => {
      const { slide } = buildChain({
        shapes: [
          grp(
            declared,
            declared,
            [
              sp({
                rect: { x: 300, y: 180, cx: 100, cy: 140 },
                fill: '<a:grpFill/>',
                name: 'left',
              }),
              hidden,
            ],
            { fill: SOLID('FF0000'), name: 'group' },
          ),
        ],
      });
      const placed = flatten(layoutSheet(slide, null));
      expect(placed.map(({ shape }) => shape.name)).toEqual(['group', 'left']);
      const probe = `g-hidden-${String(at + 1)}`;
      const check = fixture.findings.groupFill.spanChecks.find((c) => c.probe === probe)!;
      expect([check.matchesContent, check.matchesHiddenToo]).toEqual([true, false]);
      const { fillBox } = placed[1]!;
      expect([fillBox.x, fillBox.x + fillBox.cx]).toEqual([
        check.contentBounds.x0,
        check.contentBounds.x1,
      ]);
    });
  });

  it('walks a grpFill up through a group that also says grpFill', () => {
    const { slide } = buildChain({
      shapes: [
        grp(
          { x: 0, y: 0, cx: 600, cy: 300 },
          { x: 0, y: 0, cx: 600, cy: 300 },
          [
            grp(
              { x: 0, y: 0, cx: 300, cy: 200 },
              { x: 0, y: 0, cx: 300, cy: 200 },
              [sp({ rect: { x: 10, y: 10, cx: 40, cy: 40 }, fill: '<a:grpFill/>', name: 'leaf' })],
              { fill: '<a:grpFill/>' },
            ),
          ],
          { fill: SOLID('00FF00') },
        ),
      ],
    });
    const leaf = flatten(layoutSheet(slide, null)).find((p) => p.shape.name === 'leaf')!;
    expect(leaf.fill?.type).toBe('solid');
    // And over the outermost group's content bounds, which is the leaf itself.
    expect(leaf.fillBox).toMatchObject({ x: 10, y: 10, cx: 40, cy: 40 });
  });

  it('paints nothing for a grpFill that reached no group', () => {
    const { slide } = buildChain({
      shapes: [sp({ rect: { x: 0, y: 0, cx: 10, cy: 10 }, fill: '<a:grpFill/>', name: 'lonely' })],
    });
    const lonely = layoutSheet(slide, null)[0]!;
    // The shape asked for a group fill and there is no group, so the answer is
    // that nothing is painted - not that the request survives unresolved.
    expect(lonely.appearance.fill?.type).toBe('group');
    expect(lonely.fill).toBeNull();
    const markup = renderSlide(slide, SIZE);
    expect(markup).toContain('fill="none"');
  });
});

/* -------------------------------------------------------------------------- */

describe('what a slide shows that it did not write', () => {
  const compositing = fixture.findings.compositing;

  function visible(slideOff: boolean, layoutOff: boolean): { master: boolean; layout: boolean } {
    const { slide } = buildChain(
      {
        shapes: [sp({ rect: { x: 380, y: 60, cx: 120, cy: 120 }, name: 'slide' })],
        ...(slideOff ? { showMasterSp: false } : {}),
      },
      {
        shapes: [sp({ rect: { x: 220, y: 60, cx: 120, cy: 120 }, name: 'layout' })],
        ...(layoutOff ? { showMasterSp: false } : {}),
      },
      { shapes: [sp({ rect: { x: 60, y: 60, cx: 120, cy: 120 }, name: 'master' })] },
    );
    const names = new Set(flatten(layoutSlide(slide, null)).map((p) => p.shape.name));
    return { master: names.has('master'), layout: names.has('layout') };
  }

  it('matches PowerPoint on all four combinations', () => {
    const table: Record<string, [boolean, boolean]> = {
      'inherit-default': [false, false],
      'inherit-slide-off': [true, false],
      'inherit-layout-off': [false, true],
      'inherit-both-off': [true, true],
    };
    for (const row of compositing) {
      const [slideOff, layoutOff] = table[row.deck]!;
      const got = visible(slideOff, layoutOff);
      expect(got.master, `${row.deck} master`).toBe(row.masterVisible);
      expect(got.layout, `${row.deck} layout`).toBe(row.layoutVisible);
    }
  });

  it('never draws an unmatched placeholder from a layout or a master', () => {
    const { slide } = buildChain(
      { shapes: [] },
      {
        shapes: [
          sp({ rect: { x: 0, y: 0, cx: 10, cy: 10 }, ph: 'type="body" idx="7"', name: 'lph' }),
        ],
      },
      {
        shapes: [
          sp({ rect: { x: 0, y: 0, cx: 10, cy: 10 }, ph: 'type="body" idx="1"', name: 'mph' }),
        ],
      },
    );
    const names = flatten(layoutSlide(slide, null)).map((p) => p.shape.name);
    expect(names).not.toContain('lph');
    expect(names).not.toContain('mph');
    expect(compositing.every((row) => !row.placeholdersVisible)).toBe(true);
  });

  it('is its own shapes alone where the caller asks for no inherited ones', () => {
    const rect = { x: 0, y: 0, cx: 914400, cy: 914400 };
    const one = (name: string) => ({ shapes: [sp({ rect, fill: SOLID('112233'), name })] });
    const { slide } = buildChain(one('own'), one('of the layout'), one('of the master'));
    const namesIn = (options: { inherited?: boolean }): (string | undefined)[] => {
      const markup = renderSlide(slide, SIZE, { idPrefix: 'n', ...options });
      return [...markup.matchAll(/data-name="([^"]*)"/g)].map(([, name]) => name);
    };
    expect(namesIn({})).toEqual(['of the master', 'of the layout', 'own']);
    expect(namesIn({ inherited: false })).toEqual(['own']);
  });

  it('orders the inherited sheets furthest first', () => {
    const { slide, layout, master } = buildChain();
    expect(inheritedSheets(slide)).toEqual([master, layout]);
    expect(inheritedSheets(layout)).toEqual([master]);
    expect(inheritedSheets(master)).toEqual([]);
  });
});

/* -------------------------------------------------------------------------- */

describe('emission', () => {
  it('renders a solid rectangle as one path with one fill', () => {
    const { slide } = buildChain({
      shapes: [sp({ rect: { x: 0, y: 0, cx: 914400, cy: 457200 }, fill: SOLID('FF8800') })],
    });
    const markup = renderSlide(slide, SIZE, { idPrefix: 't' });
    expect(markup).toContain('viewBox="0 0 12192000 6858000"');
    expect(markup).toContain('fill="#FF8800"');
    expect(markup.match(/<path /g)?.length).toBe(1);
  });

  it('emits one path per a:path, so a preset can fill one and stroke another', () => {
    const { slide } = buildChain({
      shapes: [
        sp({
          rect: { x: 0, y: 0, cx: 914400, cy: 914400 },
          prst: 'smileyFace',
          fill: SOLID('FFCC00'),
          line: '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',
        }),
      ],
    });
    const markup = renderSlide(slide, SIZE, { idPrefix: 't' });
    // A filled face and an unfilled mouth: two paths, and one of them says so.
    expect((markup.match(/<path /g) ?? []).length).toBeGreaterThan(1);
    expect(markup).toContain('fill="none"');
  });

  it('strokes no path that says it has no stroke', () => {
    const pathOf = (attrs: string, y: number): string =>
      `<a:path w="100" h="100" ${attrs}><a:moveTo><a:pt x="0" y="${String(y)}"/></a:moveTo>` +
      `<a:lnTo><a:pt x="100" y="${String(y)}"/></a:lnTo><a:lnTo><a:pt x="50" y="50"/></a:lnTo></a:path>`;
    const custom = sp({
      rect: { x: 0, y: 0, cx: 914400, cy: 914400 },
      noGeom: true,
      fill: SOLID('FFCC00'),
      line: `<a:ln w="12700">${SOLID('000000')}</a:ln>`,
    }).replace(
      '</a:xfrm>',
      `</a:xfrm><a:custGeom><a:avLst/><a:pathLst>${pathOf('stroke="0"', 0)}${pathOf('fill="none"', 100)}` +
        '</a:pathLst></a:custGeom>',
    );
    const markup = renderSlide(buildChain({ shapes: [custom] }).slide, SIZE, { idPrefix: 't' });
    const inks = [...markup.matchAll(/<path [^>]*?fill="([^"]*)"[^>]*? stroke="([^"]*)"/g)];
    expect(inks.map(([, fill, stroke]) => [fill, stroke])).toEqual([
      ['#FFCC00', 'none'],
      ['none', '#000000'],
    ]);
  });

  it('paints every fill of a preset before its first line, and both of one path in one node', () => {
    const inks = (prst: string, more = ''): (readonly [isFilled: boolean, isLined: boolean])[] => {
      const line = `<a:ln w="12700">${SOLID('000000')}</a:ln>${more}`;
      const shape = sp({
        rect: { x: 0, y: 0, cx: 914400, cy: 914400 },
        prst,
        fill: SOLID('FFCC00'),
        line,
      });
      const markup = renderSlide(buildChain({ shapes: [shape] }).slide, SIZE, { idPrefix: 't' });
      return [...markup.matchAll(/<path [^>]*?fill="([^"]*)"[^>]*? stroke="([^"]*)"/g)].map(
        ([, fill, stroke]) => [fill !== 'none', stroke !== 'none'] as const,
      );
    };
    for (const prst of presetNames()) {
      const painted = inks(prst);
      const [fills, lines] = [0, 1].map((i) => painted.flatMap((one, at) => (one[i] ? [at] : [])));
      expect(fills?.at(-1) ?? 0, prst).toBeLessThanOrEqual(lines?.[0] ?? Infinity);
    }
    const [fill, line, both] = [
      [true, false],
      [false, true],
      [true, true],
    ];
    expect(inks('rect')).toEqual([both]);
    expect(inks('smileyFace')).toEqual([fill, both, line, line]);
    // A cross that comes before the box it is drawn on (C16, `order`).
    expect(inks('chartPlus')).toEqual([fill, line]);
    expect(inks('squareTabs')).toEqual([fill, fill, fill, fill, line, line, line, line]);
    const inner = '<a:effectLst><a:innerShdw><a:srgbClr val="000000"/></a:innerShdw></a:effectLst>';
    expect(inks('rect', inner)).toEqual([fill, line]);
  });

  it('turns a flipped, rotated shape the way PowerPoint wrote it', () => {
    const { slide } = buildChain({
      shapes: [
        sp({
          rect: { x: 0, y: 0, cx: 200, cy: 100 },
          rot: 330,
          flipH: true,
          fill: SOLID('112233'),
        }),
      ],
    });
    const markup = renderSlide(slide, SIZE, { idPrefix: 't' });
    expect(markup).toContain('rotate(330) scale(-1 1)');
  });

  it('gives every slide its own id space', () => {
    const { slide } = buildChain({
      shapes: [
        sp({
          rect: { x: 0, y: 0, cx: 100, cy: 100 },
          fill:
            '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>' +
            '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst>' +
            '<a:lin ang="0"/></a:gradFill>',
        }),
      ],
    });
    const a = renderSlide(slide, SIZE, { idPrefix: 'a' });
    const b = renderSlide(slide, SIZE, { idPrefix: 'b' });
    expect(a).toContain('url(#a-1)');
    expect(b).toContain('url(#b-1)');
    expect(a).not.toEqual(b);
  });

  it('spans a gradient across the shape rather than collapsing it at one end', () => {
    // The bug this replaces: `svgStops` returns a fraction and this package
    // divided it by a hundred thousand again, putting every stop at zero and
    // painting the whole shape in the last stop's colour. Nothing in the unit
    // tests noticed; the pixel comparison against PowerPoint failed on
    // seventeen samples at once.
    const { slide } = buildChain({
      shapes: [
        sp({
          rect: { x: 0, y: 0, cx: 400, cy: 200 },
          fill:
            '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>' +
            '<a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs></a:gsLst>' +
            '<a:lin ang="0" scaled="0"/></a:gradFill>',
        }),
      ],
    });
    const markup = renderSlide(slide, SIZE, { idPrefix: 'g' });
    const offsets = [...markup.matchAll(/<stop offset="([^"]+)"/g)].map((m) => Number(m[1]));
    expect(offsets.length).toBeGreaterThan(1);
    expect(Math.min(...offsets)).toBe(0);
    expect(Math.max(...offsets)).toBe(1);
    // And the ramp runs left to right across the shape, in user units.
    expect(markup).toContain('gradientUnits="userSpaceOnUse"');
    expect(markup).toMatch(/x1="0" y1="100" x2="400" y2="100"/);
  });

  it('draws a pattern in tiles of a physical size, which do not grow with the shape', () => {
    const { slide } = buildChain({
      shapes: [
        sp({
          rect: { x: 0, y: 0, cx: 400, cy: 200 },
          fill:
            '<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr>' +
            '<a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill>',
        }),
      ],
    });
    const markup = renderSlide(slide, SIZE, { idPrefix: 'p' });
    expect(markup).toContain('patternUnits="userSpaceOnUse"');
    // `resolvePattern` returns the *minimal* period, which for a half-tone is
    // two pixels rather than the full eight-pixel tile - 19050 EMU, or one and
    // a half points. Same picture, a quarter of the nodes.
    expect(markup).toContain('width="19050" height="19050"');
    expect(markup).toContain('fill="#FF0000"');
    // A shape in the slide's corner has the slide's own space.
    expect(markup).not.toContain('patternTransform');
  });

  it('escapes a shape name that would otherwise close the tag', () => {
    const { slide } = buildChain({
      shapes: [sp({ rect: { x: 0, y: 0, cx: 10, cy: 10 }, name: 'a&quot;b' })],
    });
    const markup = renderSlide(slide, SIZE, { idPrefix: 't' });
    expect(markup).toContain('data-name="a&quot;b"');
    expect(markup).not.toContain('data-name="a"b"');
  });

  it('paints a background from the master when the slide states none', () => {
    const { slide } = buildChain(
      {},
      {},
      { bg: `<p:bg><p:bgPr>${SOLID('ABCDEF')}<a:effectLst/></p:bgPr></p:bg>` },
    );
    const markup = renderSlide(slide, SIZE, { idPrefix: 't' });
    expect(markup).toContain('data-role="background"');
    expect(markup).toContain('fill="#ABCDEF"');
  });

  it('refuses a preset nobody has heard of', () => {
    const { slide } = buildChain({
      shapes: [sp({ rect: { x: 0, y: 0, cx: 10, cy: 10 }, prst: 'notAShape' })],
    });
    expect(() => renderSlide(slide, SIZE)).toThrow(RenderError);
    try {
      renderSlide(slide, SIZE);
    } catch (error) {
      expect((error as RenderError).code).toBe('RENDER_UNKNOWN_PRESET');
    }
  });

  it('serializes the same tree slideNode builds', () => {
    const { slide } = buildChain({
      shapes: [sp({ rect: { x: 0, y: 0, cx: 10, cy: 10 }, fill: SOLID('010203') })],
    });
    const rendered = slideNode(slide, SIZE, { idPrefix: 't' });
    expect(serializeSvg(rendered.node)).toBe(renderSlide(slide, SIZE, { idPrefix: 't' }));
  });
});

/* -------------------------------------------------------------------------- */

describe('geometry the model now carries', () => {
  it('honours an a:avLst override rather than the preset default', () => {
    const withDefault = buildChain({
      shapes: [sp({ rect: { x: 0, y: 0, cx: 400, cy: 400 }, prst: 'roundRect' })],
    }).slide;
    const overridden = parseSheet(
      parseXmlString(
        `<p:sld ${NS}><p:cSld name="s">${SP_TREE_HEAD}` +
          '<p:sp><p:nvSpPr><p:cNvPr id="9" name="r"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
          '<a:xfrm><a:off x="0" y="0"/><a:ext cx="400" cy="400"/></a:xfrm>' +
          '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 5000"/></a:avLst>' +
          '</a:prstGeom></p:spPr></p:sp></p:spTree></p:cSld>' +
          '<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>',
      ).root,
      '/ppt/slides/slide1.xml',
    );
    const a = layoutSheet(withDefault, null)[0]!;
    const b = layoutSheet(
      { ...overridden, parent: null, theme: null, tableStyles: new Map() },
      null,
    )[0]!;
    expect(a.geometry?.paths[0]?.d).not.toBe(b.geometry?.paths[0]?.d);
  });

  it('lets a slide placeholder inherit its outline from the layout', () => {
    const { slide } = buildChain(
      { shapes: [sp({ ph: 'idx="1"', name: 'ph', noGeom: true })] },
      {
        shapes: [
          sp({
            rect: { x: 100, y: 200, cx: 300, cy: 150 },
            ph: 'idx="1"',
            prst: 'ellipse',
            fill: SOLID('123456'),
          }),
        ],
      },
    );
    const placed = layoutSheet(slide, null)[0]!;
    expect(placed.frame).toMatchObject({ x: 100, y: 200, cx: 300, cy: 150 });
    expect(placed.geometry?.name).toBe('ellipse');
  });

  it('renders an orphan placeholder at the origin with no size', () => {
    const { slide } = buildChain(
      { shapes: [sp({ ph: 'idx="9"', name: 'orphan' })] },
      { shapes: [] },
    );
    const placed: Placed = layoutSheet(slide, null)[0]!;
    expect(placed.frame).toMatchObject({ x: 0, y: 0, cx: 0, cy: 0 });
  });

  it('reads an a:custGeom the same way it reads a preset', () => {
    const shape: Shape = layoutSheet(
      buildChain({
        shapes: [
          '<p:sp><p:nvSpPr><p:cNvPr id="7" name="cg"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
            '<a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm>' +
            '<a:custGeom><a:avLst/><a:gdLst/><a:pathLst><a:path w="100" h="100">' +
            '<a:moveTo><a:pt x="0" y="0"/></a:moveTo>' +
            '<a:lnTo><a:pt x="100" y="0"/></a:lnTo>' +
            '<a:lnTo><a:pt x="100" y="100"/></a:lnTo>' +
            '<a:close/></a:path></a:pathLst></a:custGeom>' +
            '</p:spPr></p:sp>',
        ],
      }).slide,
      null,
    )[0]!.shape;
    expect(shape.geometry?.kind).toBe('custom');
    const placed = layoutSheet(buildChain({ shapes: [] }).slide, null);
    expect(placed).toEqual([]);
  });
});

/* -------------------------------------------------------------------------- */

describe('strokes', () => {
  it('does not scale a stroke with the group around it', () => {
    const { slide } = buildChain({
      shapes: [
        grp({ x: 0, y: 0, cx: 800, cy: 400 }, { x: 0, y: 0, cx: 400, cy: 200 }, [
          sp({
            rect: { x: 0, y: 0, cx: 100, cy: 50 },
            line: '<a:ln w="50800"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',
            name: 'leaf',
          }),
        ]),
      ],
    });
    const markup = renderSlide(slide, SIZE, { idPrefix: 't' });
    // Four points, doubled by the group in position and not in weight.
    expect(markup).toContain('stroke-width="50800"');
    expect(fixture.findings.strokeScale.weightAfterUngroup).toBe(4);
    expect(fixture.findings.strokeScale.strokeIsScaled).toBe(false);
  });

  it('fills an inset pen as the band inside the outline, with nothing stroked or clipped', async () => {
    const { slide } = buildChain({
      shapes: [
        sp({
          rect: { x: 127000, y: 127000, cx: 508000, cy: 254000 },
          line: '<a:ln w="50800" algn="in"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',
        }),
      ],
    });
    const markup = renderSlide(slide, SIZE, { idPrefix: 'i' });
    expect(markup).not.toContain('stroke-width');
    expect(markup).not.toContain('clip');
    // A 4 pt pen in a box from 10 to 50 across and from 10 to 30 down, at a pixel to the point.
    const { ink } = await rasterOf(
      markup.replace('<svg ', '<svg width="960" height="540" '),
      960,
      540,
    );
    const across = Array.from({ length: 60 }, (_, x) => ink(x, 20));
    const down = Array.from({ length: 40 }, (_, y) => ink(30, y));
    const inked = (row: readonly number[]): number[] => row.flatMap((v, i) => (v === 0 ? [] : [i]));
    expect(inked(across)).toEqual([10, 11, 12, 13, 46, 47, 48, 49]);
    expect(inked(down)).toEqual([10, 11, 12, 13, 26, 27, 28, 29]);
    expect(new Set([...across, ...down])).toEqual(new Set([0, 1]));
  });

  it('draws nothing for a shape marked hidden', () => {
    const { slide } = buildChain({
      shapes: [
        sp({
          rect: { x: 0, y: 0, cx: 100, cy: 100 },
          fill: SOLID('FF0000'),
          name: 'gone',
          hidden: true,
        }),
        sp({ rect: { x: 200, y: 0, cx: 100, cy: 100 }, fill: SOLID('00FF00'), name: 'here' }),
      ],
    });
    expect(layoutSheet(slide, null).map((p) => p.shape.name)).toEqual(['here']);
    const markup = renderSlide(slide, SIZE, { idPrefix: 'h' });
    expect(markup).not.toContain('data-name="gone"');
    expect(markup).toContain('data-name="here"');
  });

  it('writes the join and the miter limit rather than leaving SVG its own', () => {
    const { slide } = buildChain({
      shapes: [
        sp({
          rect: { x: 0, y: 0, cx: 100, cy: 100 },
          line: '<a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>',
        }),
      ],
    });
    const markup = renderSlide(slide, SIZE, { idPrefix: 't' });
    // Office is round and 8; SVG's own defaults are miter and 4.
    expect(markup).toContain('stroke-linejoin="round"');
    expect(markup).toContain('stroke-miterlimit="8"');
    expect(markup).toContain('stroke-linecap="butt"');
  });
});

/* -------------------------------------------------------------------------- */

/**
 * A picture's outline sits wholly outside its box - 12pt out and none in, of a
 * 12pt line - where a shape's default band straddles the geometry at 6 and 6.
 * Both numbers are read off `corpus/ground-truth/pictures.json`, so the two
 * constructions below are asserted against PowerPoint rather than each other.
 */
describe('strokes at a named width, re-derived from F2', () => {
  const BLACK = '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>';
  const ln = (w: string, extra = ''): string => `<a:ln w="${w}">${BLACK}${extra}</a:ln>`;
  // A 400-pt line across the slide at y = 100 pt, the F2 hairline probe's own geometry.
  const LINE_RECT = { x: 1270000, y: 1270000, cx: 5080000, cy: 0 };
  const lineSlide = (line: string): Sheet =>
    buildChain({ shapes: [sp({ rect: LINE_RECT, prst: 'line', line, name: 'probe' })] }).slide;
  /** How wide a level line is drawn: its stroke, or what a pixel sweeps along it (ADR 0071). */
  const strokeWidth = (markup: string): string => {
    const [path = ''] = /<path\b[^>]*>/.exec(markup) ?? [];
    const width = / stroke-width="([^"]+)"/.exec(path)?.[1] ?? 'none';
    if (width !== '0') return width;
    const rows = numbers(/ d="([^"]+)"/.exec(path)?.[1]).filter((_, i) => i % 2 === 1);
    return String(Math.max(...rows) - Math.min(...rows));
  };

  it('draws a w="0" line as one device pixel at the width it is asked for', () => {
    const slide = lineSlide(ln('0'));
    expect(strokeWidth(renderSlide(slide, SIZE, { idPrefix: 'h', width: 960 }))).toBe('12700');
    expect(strokeWidth(renderSlide(slide, SIZE, { idPrefix: 'h', width: 3840 }))).toBe('3175');
    expect(strokeWidth(renderSlide(slide, SIZE, { idPrefix: 'h', width: 120 }))).toBe('101600');
    expect(zoom.findings.hairline).toBe('H1');
  });

  it('draws a w="0" line as one screen pixel that no transform scales when no width is named', () => {
    const markup = renderSlide(lineSlide(ln('0')), SIZE, { idPrefix: 'h' });
    expect(markup).toContain('stroke-width="1"');
    expect(markup).toContain('vector-effect="non-scaling-stroke"');
  });

  it('draws a dashed hairline solid', () => {
    const slide = lineSlide(ln('0', '<a:prstDash val="dash"/>'));
    expect(renderSlide(slide, SIZE, { idPrefix: 'd', width: 960 })).not.toContain(
      'stroke-dasharray',
    );
    expect(renderSlide(slide, SIZE, { idPrefix: 'd' })).not.toContain('stroke-dasharray');
    expect(zoom.findings.dashOnHairline).toBe('D1');
  });

  it('rounds a stroke to whole pixels at the named width, never under one', () => {
    const quarter = lineSlide(ln('3175'));
    const oneAndAHalf = lineSlide(ln('19050'));
    const elevenTenths = lineSlide(ln('13970'));
    expect(strokeWidth(renderSlide(quarter, SIZE, { idPrefix: 'q', width: 960 }))).toBe('12700');
    expect(strokeWidth(renderSlide(oneAndAHalf, SIZE, { idPrefix: 'q', width: 960 }))).toBe(
      '25400',
    );
    expect(strokeWidth(renderSlide(elevenTenths, SIZE, { idPrefix: 'q', width: 3840 }))).toBe(
      '12700',
    );
    // No width names no device, and the true width stays.
    expect(strokeWidth(renderSlide(oneAndAHalf, SIZE, { idPrefix: 'q' }))).toBe('19050');
    expect(zoom.findings.thin).toBe('T4');
  });

  it('rounds to the device pixels of a 2x display: the strokes of twice the width', () => {
    const slide = lineSlide(ln('3175'));
    const rootSize = /\swidth="\d+" height="\d+"/;
    const doubled = renderSlide(slide, SIZE, {
      idPrefix: 'r',
      width: 960,
      height: 540,
      devicePixelRatio: 2,
    });
    const twice = renderSlide(slide, SIZE, { idPrefix: 'r', width: 1920, height: 1080 });
    expect(strokeWidth(doubled)).toBe('6350');
    expect(doubled.replace(rootSize, '')).toBe(twice.replace(rootSize, ''));
    expect(doubled).toContain('width="960"');
    // The ratio is a device: without one there is nothing for it to name.
    expect(() => renderSlide(slide, SIZE, { idPrefix: 'r', devicePixelRatio: 2 })).toThrow(
      RenderError,
    );
    expect(() =>
      renderSlide(slide, SIZE, { idPrefix: 'r', width: 960, devicePixelRatio: 0 }),
    ).toThrow(RenderError);
  });

  it('draws a picture border at the drawn width, on a frame outset by half the true width at every zoom', () => {
    const id = nextId++;
    const pic =
      `<p:pic><p:nvPicPr><p:cNvPr id="${String(id)}" name="picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
      '<p:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      '<p:spPr><a:xfrm><a:off x="1270000" y="1270000"/><a:ext cx="3810000" cy="1270000"/></a:xfrm>' +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ln('3175')}</p:spPr></p:pic>`;
    const { slide } = buildChain({ shapes: [pic] });
    const at960 = renderSlide(slide, SIZE, { idPrefix: 'p', width: 960 });
    const at240 = renderSlide(slide, SIZE, { idPrefix: 'p', width: 240 });
    const borderOf = (markup: string): string =>
      /<path [^>]*data-band="out"[^>]*>/.exec(markup)?.[0] ?? '';
    // A quarter point is one pixel at 960 and four points at 240.
    expect(borderOf(at960)).toContain('stroke-width="12700"');
    expect(borderOf(at240)).toContain('stroke-width="50800"');
    // The frame it is drawn on is outset by an eighth of a point at both: the same path.
    for (const markup of [at960, at240]) {
      expect(outlinesOf(borderOf(markup))).toEqual([outsetBox(3810000, 1270000, 3175 / 2)]);
    }
    expect(zoom.findings.border).toBe('T4');
  });

  /** Ink per column across a horizontal line, from the SVG drawn at `width` in this browser. */
  async function inkAcross(markup: string, width: number, height: number): Promise<number> {
    const { ink } = await rasterOf(markup, width, height);
    const scale = width / 960;
    let total = 0;
    let columns = 0;
    for (
      let x = Math.round(150 * scale);
      x <= Math.round(450 * scale);
      x += Math.max(1, Math.round(10 * scale))
    ) {
      for (let y = Math.round(84 * scale); y <= Math.round(116 * scale); y++) total += ink(x, y);
      columns += 1;
    }
    return total / columns;
  }

  it('inks one pixel per column at 240 and at 3840 wide, as PowerPoint does', async () => {
    const slide = lineSlide(ln('0'));
    const at = (width: number): Promise<number> =>
      inkAcross(
        renderSlide(slide, SIZE, { idPrefix: 'r', width, height: (width * 9) / 16 }),
        width,
        (width * 9) / 16,
      );
    const [small, reference, large] = await Promise.all([at(240), at(960), at(3840)]);
    expect(Math.abs(small - 1)).toBeLessThanOrEqual(zoom.tolerancePx);
    expect(Math.abs(reference - 1)).toBeLessThanOrEqual(zoom.tolerancePx);
    expect(Math.abs(large - 1)).toBeLessThanOrEqual(zoom.tolerancePx);
    // A stroke that scaled with the slide would ink four times as much at 4x.
    expect(Math.abs(large - 4 * reference)).toBeGreaterThan(1);
  });
});

describe('the device grid, re-derived from F3', () => {
  const BLACK = '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>';
  const ln = (pt: number): string => `<a:ln w="${String(Math.round(pt * 12700))}">${BLACK}</a:ln>`;
  const PT = 12700;
  // A rectangle a quarter point past the grid on both axes, so nothing about it is a pixel edge.
  const RECT = { x: 100.25 * PT, y: 60.25 * PT, cx: 160 * PT, cy: 100 * PT };
  const at = (markup: string, width: number | undefined, extra = {}): string =>
    renderSlide(buildChain({ shapes: [markup] }).slide, SIZE, {
      idPrefix: 'g',
      ...(width === undefined ? {} : { width }),
      ...extra,
    });
  const pathTags = (markup: string): string[] => markup.match(/<path\b[^>]*>/g) ?? [];
  const crisp = (tag: string): boolean => tag.includes('shape-rendering="crispEdges"');
  const shift = (tag: string): string | null =>
    /transform="translate\(([^)]*)\)"/.exec(tag)?.[1] ?? null;

  it('draws an axis-aligned outline crisp, an odd pen half a device pixel on and an even pen where it lies', () => {
    const one = pathTags(at(sp({ rect: RECT, line: ln(1) }), 960));
    expect(one).toHaveLength(1);
    expect(crisp(one[0]!)).toBe(true);
    expect(shift(one[0]!)).toBe('6350 6350');
    // Two pixels at 960: even, no shift. Three at 1.5 pt and 1920: odd, half of 1/2 pt.
    expect(shift(pathTags(at(sp({ rect: RECT, line: ln(2) }), 960))[0]!)).toBeNull();
    expect(shift(pathTags(at(sp({ rect: RECT, line: ln(1.5) }), 1920))[0]!)).toBe('3175 3175');
    // A hairline is one pixel, so it moves too; at 240 that half pixel is two points.
    expect(shift(pathTags(at(sp({ rect: RECT, line: ln(0) }), 240))[0]!)).toBe('25400 25400');
    // The 2x display doubles the pen: what was odd is even.
    expect(
      shift(pathTags(at(sp({ rect: RECT, line: ln(1) }), 960, { devicePixelRatio: 2 }))[0]!),
    ).toBeNull();
    expect(snap.findings.stroke).toBe('SP');
  });

  it('draws a fill crisp with no shift, and a curve or a turned edge antialiased where it lies', () => {
    const fill = pathTags(at(sp({ rect: RECT, fill: BLACK }), 960))[0]!;
    expect(crisp(fill)).toBe(true);
    expect(shift(fill)).toBeNull();
    // Under an odd pen the fill keeps its rows and the pen alone moves: two paths, not one.
    const underOdd = pathTags(at(sp({ rect: RECT, fill: BLACK, line: ln(1) }), 960));
    expect(underOdd).toHaveLength(2);
    expect(underOdd[0]).toContain('fill="#000000" stroke="none"');
    expect(crisp(underOdd[0]!)).toBe(true);
    expect(shift(underOdd[0]!)).toBeNull();
    expect(underOdd[1]).toContain('fill="none"');
    expect(shift(underOdd[1]!)).toBe('6350 6350');
    expect(underOdd[1]).toContain('stroke="#000000"');
    // Under an even pen nothing moves, and the two paths stay two so a zoom changes no structure.
    const underEven = pathTags(at(sp({ rect: RECT, fill: BLACK, line: ln(2) }), 960));
    expect(underEven).toHaveLength(2);
    expect(shift(underEven[1]!)).toBeNull();
    expect(pathTags(at(sp({ rect: RECT, fill: BLACK, line: ln(2) }), undefined))).toHaveLength(1);
    for (const turned of [
      sp({ rect: RECT, line: ln(1), prst: 'ellipse' }),
      sp({ rect: RECT, line: ln(1), prst: 'roundRect' }),
      sp({ rect: RECT, line: ln(1), rot: 30 }),
      sp({ rect: RECT, line: ln(1), prst: 'triangle' }),
      sp({ rect: RECT, fill: BLACK, prst: 'ellipse' }),
    ]) {
      const tags = pathTags(at(turned, 960));
      expect(tags.length).toBeGreaterThan(0);
      for (const tag of tags) {
        expect(crisp(tag), tag).toBe(false);
        expect(shift(tag), tag).toBeNull();
      }
    }
    expect(snap.findings.fill).toBe('ER');
    expect(snap.findings.ellipse).toBe('SQ');
  });

  it('turns the half pixel with the shape, so it is still down and right on the slide', () => {
    const turned = (rot: number, flipH = false, flipV = false): string | null =>
      shift(pathTags(at(sp({ rect: RECT, line: ln(1), rot, flipH, flipV }), 960))[0]!);
    // The local vector the frame's own inverse maps half a device pixel down and right onto.
    const expected = (rot: number, flipH = false, flipV = false): string => {
      const frame = { ...RECT, rot, flipH, flipV };
      const origin = inverseFramePoint(frame, { x: 0, y: 0 });
      const moved = inverseFramePoint(frame, { x: 6350, y: 6350 });
      return `${num(Math.round(moved.x - origin.x))} ${num(Math.round(moved.y - origin.y))}`;
    };
    for (const [rot, flipH, flipV] of [
      [0, false, false],
      [90, false, false],
      [180, false, false],
      [270, false, false],
      [0, true, false],
      [0, false, true],
      [90, true, false],
      [270, true, true],
    ] as const) {
      expect(turned(rot, flipH, flipV), `${String(rot)} ${String(flipH)} ${String(flipV)}`).toBe(
        expected(rot, flipH, flipV),
      );
    }
    expect(turned(90)).toBe('6350 -6350');
    // Three turns of 1.2, 8.1 and -9.3 degrees leave it upright, and come to 360 as numbers.
    const back = sp({ rect: RECT, line: ln(1), rot: 9.3 });
    const nested = grp(RECT, RECT, [grp(RECT, RECT, [back], { rot: 8.1, flipH: true })], {
      rot: 1.2,
    });
    expect(shift(pathTags(at(nested, 960))[0]!)).toBe(expected(0, true));
    // A quarter turn keeps every edge on an axis, and the export snaps it: 24 of 24.
    expect(crisp(pathTags(at(sp({ rect: RECT, line: ln(1), rot: 90 }), 960))[0]!)).toBe(true);
    expect(snap.findings.rotated).toBe('SP');
  });

  it('snaps a rectilinear custom geometry and not one with a diagonal', () => {
    const pt = (x: number, y: number): string =>
      `<a:pt x="${String(x * PT)}" y="${String(y * PT)}"/>`;
    const custom = (points: readonly [number, number][]): string =>
      sp({
        rect: RECT,
        line: ln(1),
        noGeom: true,
      }).replace(
        '</a:xfrm>',
        `</a:xfrm><a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>` +
          `<a:pathLst><a:path w="${String(160 * PT)}" h="${String(100 * PT)}"><a:moveTo>${pt(...points[0]!)}</a:moveTo>` +
          points
            .slice(1)
            .map(([x, y]) => `<a:lnTo>${pt(x, y)}</a:lnTo>`)
            .join('') +
          '<a:close/></a:path></a:pathLst></a:custGeom>',
      );
    const ell = custom([
      [0, 0],
      [160, 0],
      [160, 40],
      [80, 40],
      [80, 100],
      [0, 100],
    ]);
    expect(crisp(pathTags(at(ell, 960))[0]!)).toBe(true);
    const chevron = custom([
      [0, 0],
      [160, 0],
      [120, 50],
      [160, 100],
      [0, 100],
    ]);
    expect(crisp(pathTags(at(chevron, 960))[0]!)).toBe(false);
  });

  it("draws a picture's border over it as one line of its own width, crisp where that is whole pixels and nothing slants", () => {
    const [w, h] = [RECT.cx, RECT.cy];
    const picture = (geometry: string): string => {
      const id = nextId++;
      return (
        `<p:pic><p:nvPicPr><p:cNvPr id="${String(id)}" name="picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
        '<p:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
        `<p:spPr><a:xfrm><a:off x="${String(RECT.x)}" y="${String(RECT.y)}"/><a:ext cx="${String(w)}" cy="${String(h)}"/></a:xfrm>` +
        `${geometry}${ln(1)}</p:spPr></p:pic>`
      );
    };
    const preset = (prst: string): string =>
      picture(`<a:prstGeom prst="${prst}"><a:avLst/></a:prstGeom>`);
    const custom = (points: readonly [number, number][], closed = true): string =>
      picture(
        `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>` +
          `<a:pathLst><a:path w="${String(w)}" h="${String(h)}"><a:moveTo><a:pt x="${String(points[0]![0])}" y="${String(points[0]![1])}"/></a:moveTo>` +
          points
            .slice(1)
            .map(([x, y]) => `<a:lnTo><a:pt x="${String(x)}" y="${String(y)}"/></a:lnTo>`)
            .join('') +
          `${closed ? '<a:close/>' : ''}</a:path></a:pathLst></a:custGeom>`,
      );
    const [nw, ne, se, sw] = [
      [0, 0],
      [w, 0],
      [w, h],
      [0, h],
    ] as const satisfies readonly [number, number][];
    // Each with the width a device of one pixel to the point draws it at, and whether nothing slants.
    const bordered = (markup: string, width: number): { fill: string; border: string } => {
      const drawn = at(markup, width, { media: WHITE });
      expect(drawn).not.toContain('clip');
      const [fill = '', border = '', ...others] = pathTags(drawn);
      expect(others).toEqual([]);
      expect(fill).toContain('stroke="none"');
      expect(border).toContain('data-band="out"');
      expect(border).toContain('fill="none"');
      expect(shift(border)).toBeNull();
      return { fill, border };
    };
    // One point is a whole pixel at 960 and 1920, a quarter of one at 240.
    for (const width of [960, 1920, 240]) {
      const { fill, border } = bordered(preset('rect'), width);
      expect(crisp(fill), String(width)).toBe(true);
      expect(crisp(border), String(width)).toBe(width >= 960);
      expect(border).not.toContain('data-device');
      expect(outlinesOf(border)).toEqual([outsetBox(w, h, PT / 2)]);
    }
    // A curve is cut into chords for one device's pixels.
    expect(bordered(preset('ellipse'), 960).border).toContain('data-device=""');
    for (const [level, points, closed] of [
      [true, [nw, ne, se, sw], true],
      [true, [sw, se, ne, nw], true],
      [false, [nw, se, ne, sw], true],
      [true, [nw, ne, se, sw], false],
    ] as const) {
      const { border } = bordered(custom([...points], closed), 960);
      expect(border).toContain(`stroke-width="${String(PT)}"`);
      expect(crisp(border)).toBe(level);
      // Four corners closed level are a frame, and the same ones left open are three sides of one.
      if (level) expect(outlinesOf(border)[0]).toHaveLength(closed ? 8 : 16);
    }
    expect(crisp(bordered(preset('roundRect'), 960).border)).toBe(false);
    expect(snap.findings.picture).toBe('ER');
    expect(snap.findings.border).toBe('BT');
  });

  it('snaps nothing when no width names a device', () => {
    for (const tag of pathTags(at(sp({ rect: RECT, line: ln(1), fill: BLACK }), undefined))) {
      expect(crisp(tag)).toBe(false);
      expect(shift(tag)).toBeNull();
    }
  });

  it('stretches into a named box as the export does, and keeps the aspect with only a width', () => {
    expect(at(sp({ rect: RECT, fill: BLACK }), 960, { height: 541 })).toContain(
      'preserveAspectRatio="none"',
    );
    expect(at(sp({ rect: RECT, fill: BLACK }), 960)).toContain(
      'preserveAspectRatio="xMidYMid meet"',
    );
    expect(zoom.findings.frameStretched).toBe(true);
  });

  /** The corners of a shape's one line on the slide, in points. */
  const lineCorners = (markup: string, { x, y }: { x: number; y: number }): string[] => {
    const at = numbers(/ d="([^"]*)"/.exec(pathTags(markup)[0] ?? '')?.[1]);
    const corners = at.flatMap((v, i) =>
      i % 2 === 0 ? [`${num((x + v) / PT)} ${num((y + (at[i + 1] ?? NaN)) / PT)}`] : [],
    );
    return [...new Set(corners)].toSorted();
  };

  it('puts a line on the rows of the height it is told, however wide they are', () => {
    const rect = { x: 100 * PT, y: 61.25 * PT, cx: 160 * PT, cy: 0 };
    const line = sp({ rect, prst: 'line', line: ln(2) });
    // A row is a point at 540 high and two at 270, where 61.25 points are nearest the 31st.
    expect(lineCorners(at(line, 960), rect)).toEqual(['100 61', '260 61']);
    expect(lineCorners(at(line, 960, { height: 540 }), rect)).toEqual(['100 61', '260 61']);
    expect(lineCorners(at(line, 960, { height: 270 }), rect)).toEqual(['100 62', '260 62']);
  });

  it('puts a closed outline with round dashes on whole pixels, and no other closed one', () => {
    const outline = (cap: string, dash = '<a:prstDash val="dash"/>'): string[] => {
      const line = `<a:ln w="25400" cap="${cap}">${BLACK}${dash}</a:ln>`;
      return lineCorners(at(sp({ rect: RECT, prst: 'triangle', line }), 960), RECT);
    };
    const written = ['100.25 160.25', '180.25 60.25', '260.25 160.25'];
    expect(outline('rnd')).toEqual(['100 160', '180 60', '260 160']);
    expect(outline('flat')).toEqual(written);
    expect(outline('sq')).toEqual(written);
    expect(outline('rnd', '')).toEqual(written);
  });

  interface SnapProbe {
    readonly id: string;
    readonly family: string;
    readonly centrePt: number;
    readonly widthPt?: number;
    readonly read: {
      readonly axis: 'x' | 'y';
      readonly at: number;
      readonly half: number;
      readonly along0: number;
      readonly along1: number;
    };
    /** Where a slanted line begins and ends down the slide. */
    readonly line?: { readonly from: number; readonly to: number };
  }
  const probesOf = (family: string): readonly SnapProbe[] =>
    (snap.probes as SnapProbe[]).filter((probe) => probe.family === family);

  type Seen = Readonly<Record<string, Readonly<Record<string, { from: number; cover: number[] }>>>>;

  const range = (from: number, to: number): number[] =>
    Array.from({ length: to - from + 1 }, (_, i) => from + i);

  /** The most a row or a column across what a probe reads is off the export's. */
  function offAcross({ width, ink }: Raster, { id, read }: SnapProbe): number {
    const { axis, at, half } = read;
    const pixelOf = (pt: number): number => Math.round((pt * width) / 960);
    const seen = (snap.measured as Seen)[id]?.[String(width)];
    if (seen === undefined) throw new Error(`${id} was not read ${String(width)} wide`);
    const along = range(pixelOf(read.along0), pixelOf(read.along1));
    return Math.max(
      ...range(pixelOf(at - half), pixelOf(at + half)).map((across) => {
        const inks = along.map((v) => (axis === 'y' ? ink(v, across) : ink(across, v)));
        const ours = inks.reduce((sum, one) => sum + one) / inks.length;
        return Math.abs(ours - (seen.cover[across - seen.from] ?? 0));
      }),
    );
  }

  const drawn = (sheet: Sheet, width: number, extra = {}): Promise<Raster> => {
    const height = (width * 9) / 16;
    const markup = renderSlide(sheet, SIZE, { idPrefix: 'f', width, height, ...extra });
    return rasterOf(markup, width, height);
  };

  /** Where F3 drew the line a probe reads, in points; one read at both its ends is its first's. */
  function lineOf({ id, family, centrePt, read, line }: SnapProbe): readonly number[] | null {
    if (line !== undefined) return [read.along0 - 96, line.from, 200, line.to - line.from];
    if (family === 'stroke') return [120, centrePt, 600, 0];
    const end = probesOf(family).find((other) => other.id === id.replace(/-start$/, '-end'));
    return end === undefined || end.id === id
      ? null
      : [centrePt, read.along0, end.centrePt - centrePt, 0];
  }

  /** F3's lines as a slide, each at the coordinates the export was asked for. */
  function linesOf(probes: readonly SnapProbe[], pen = (width: number): number => width): Sheet {
    const shapes = probes.flatMap((probe) => {
      const at = lineOf(probe);
      if (at === null) return [];
      const [x = NaN, y = NaN, cx = NaN, cy = NaN] = at.map((pt) => Math.round(pt * PT));
      const line = ln(pen(probe.widthPt ?? 0));
      return [sp({ rect: { x, y, cx, cy }, prst: 'line', line, name: probe.id })];
    });
    return buildChain({ shapes }).slide;
  }

  const level = probesOf('stroke').filter(({ read }) => read.axis === 'y');

  it.each([
    ['level line', level, 28],
    ["level line's ends", probesOf('end'), 24],
    ['nearly level line', probesOf('slant'), 4],
  ] as const)(
    'inks what PowerPoint inked of every %s, at the scales the page draws at',
    async (_, probes, count) => {
      expect(probes).toHaveLength(count);
      for (const width of [240, 480, 960, 1920]) {
        const picture = await drawn(linesOf(probes), width);
        for (const probe of probes) {
          const off = offAcross(picture, probe);
          expect(off, `${probe.id}@${String(width)}`).toBeLessThanOrEqual(snap.tolerance);
        }
      }
    },
  );

  it('would not, drawn antialiased where it lies: the same probes straddle two rows', async () => {
    // The pen in whole pixels, on the line as it is written.
    const sheet = linesOf(level, (width) => Math.max(1, Math.round(width)));
    const lying = renderSlide(sheet, SIZE, { idPrefix: 'u' });
    const picture = await rasterOf(
      lying.replace('<svg ', '<svg width="960" height="540" '),
      960,
      540,
    );
    // Every odd pen, and every even pen off the grid: 25 of 28.
    expect(level.filter((probe) => offAcross(picture, probe) > snap.tolerance)).toHaveLength(25);
  });

  /** F3's border probes as a slide: a white picture with a border, at the export's coordinates. */
  function borderSlide(): { sheet: Sheet; probes: readonly SnapProbe[] } {
    const probes = probesOf('border');
    const shapes = probes.map((probe) => {
      const id = nextId++;
      const x = probe.read.along0 - 30;
      return (
        `<p:pic><p:nvPicPr><p:cNvPr id="${String(id)}" name="${probe.id}"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
        '<p:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
        `<p:spPr><a:xfrm><a:off x="${String(Math.round(x * PT))}" y="${String(Math.round(probe.centrePt * PT))}"/>` +
        `<a:ext cx="${String(160 * PT)}" cy="${String(80 * PT)}"/></a:xfrm>` +
        `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${ln(probe.widthPt ?? 0)}</p:spPr></p:pic>`
      );
    });
    return { sheet: buildChain({ shapes }).slide, probes };
  }

  it('inks the rows PowerPoint inked on every border probe at 960, and at 240 all but a frame edge on a half', async () => {
    const { sheet, probes } = borderSlide();
    expect(probes).toHaveLength(8);
    for (const width of [960, 240]) {
      const picture = await drawn(sheet, width, { media: WHITE });
      const errors = probes.map((probe) => ({ probe, error: offAcross(picture, probe) }));
      if (width === 960) {
        for (const { probe, error } of errors) {
          expect(error, `${probe.id}@960`).toBeLessThanOrEqual(snap.tolerance);
        }
      } else {
        // The 2-pt probes' frame edge is 102.5 px here: the export rounds it to 103, ours stays.
        const missed = errors.filter(({ error }) => error > snap.tolerance);
        expect(missed.map(({ probe }) => probe.id)).toEqual(
          ['0', '0_25', '0_5', '0_75'].map((o) => `border-2-${o}`),
        );
        for (const { error } of missed) {
          expect(error).toBeGreaterThanOrEqual(0.24);
          expect(error).toBeLessThanOrEqual(0.26);
        }
      }
    }
  });

  it('inks the rows PowerPoint inked of every algn="in" probe, at the scales the page draws at', async () => {
    const probes = probesOf('inset');
    expect(probes).toHaveLength(8);
    const shapes = probes.map((probe) =>
      sp({
        rect: {
          x: Math.round((probe.read.along0 - 30) * PT),
          y: Math.round(probe.centrePt * PT),
          cx: 160 * PT,
          cy: 80 * PT,
        },
        line: `<a:ln w="${String(Math.round((probe.widthPt ?? 0) * PT))}" algn="in">${BLACK}</a:ln>`,
        name: probe.id,
      }),
    );
    const sheet = buildChain({ shapes }).slide;
    for (const width of [240, 480, 960, 1920]) {
      const picture = await drawn(sheet, width);
      for (const probe of probes) {
        const off = offAcross(picture, probe);
        expect(off, `${probe.id}@${String(width)}`).toBeLessThanOrEqual(snap.tolerance);
      }
    }
    expect(snap.findings.inset).toBe('IN');
  });
});

describe('the outline band, re-derived', () => {
  const WIDTH = 152400;
  const LINE = `<a:ln w="${String(WIDTH)}"><a:solidFill><a:srgbClr val="FF00FF"/></a:solidFill></a:ln>`;
  const RECT = { x: 0, y: 0, cx: 1371600, cy: 1371600 };

  function pic(): string {
    const id = nextId++;
    return (
      `<p:pic><p:nvPicPr><p:cNvPr id="${String(id)}" name="picture"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr>` +
      '<p:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>' +
      `<p:spPr><a:xfrm><a:off x="${String(RECT.x)}" y="${String(RECT.y)}"/>` +
      `<a:ext cx="${String(RECT.cx)}" cy="${String(RECT.cy)}"/></a:xfrm>` +
      `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${LINE}</p:spPr></p:pic>`
    );
  }

  const band = pictures.outlineBands;

  it("puts a rectangular picture's pen on the frame outset by half the width, so the whole width lies outside", () => {
    expect(band.picture.outsidePt + band.picture.insidePt).toBe(pictures.outlinePt);
    expect(band.picture.insidePt).toBe(0);
    const markup = renderSlide(buildChain({ shapes: [pic()] }).slide, SIZE, { idPrefix: 'o' });
    const border = [...markup.matchAll(/<path [^>]*>/g)]
      .map((m) => m[0])
      .find((tag) => tag.includes('data-band="out"'))!;
    expect(border).toContain(`stroke-width="${String(WIDTH)}"`);
    expect(outlinesOf(border)).toEqual([outsetBox(RECT.cx, RECT.cy, WIDTH / 2)]);
    expect(markup).not.toContain('clip');
  });

  it("puts any other picture's pen on its own outline moved out as far", async () => {
    const rounded = pic().replace('prst="rect"', 'prst="roundRect"');
    const { slide } = buildChain({ shapes: [rounded] });
    const markup = renderSlide(slide, SIZE, { idPrefix: 'o', width: 480, height: 270 });
    expect(markup).toContain(`stroke-width="${String(WIDTH)}"`);
    expect(markup).toContain('data-band="out"');
    expect(markup).not.toContain('clip');
    // Half a pixel to the point: the picture is 54 pixels wide and the pen six more on every side.
    const { rgb } = await rasterOf(markup, 480, 270);
    const [pen, page] = [
      [255, 0, 255],
      [255, 255, 255],
    ];
    expect([50, 52, 55, 58, 61].map((x) => rgb(x, 27))).toEqual([page, page, pen, pen, page]);
  });

  it('draws the border over the picture: the fill is one path and the pen another, after it', async () => {
    const width = 480;
    const markup = renderSlide(buildChain({ shapes: [pic()] }).slide, SIZE, {
      idPrefix: 'k',
      media: RED,
      width,
      height: 270,
    });
    const paths = [...markup.matchAll(/<path [^>]*>/g)].map((m) => m[0]);
    expect(paths).toHaveLength(2);
    expect(paths[0]).toContain('fill="url(#k-1)"');
    expect(paths[1]).toContain('fill="none"');
    expect(paths[1]).toContain('data-band="out"');
    // And the pixel inside the frame is the picture's, not the page's white.
    const { rgb } = await rasterOf(markup, width, 270);
    // The picture is 108 pt square at 0.5 px/pt; sample its centre.
    expect(rgb(27, 27)).toEqual([255, 0, 0]);
  });

  it('leaves a shape band centred, with no clip at all', () => {
    expect(band.shape.insidePt).toBe(pictures.outlinePt / 2);
    expect(band.shape.outsidePt).toBe(pictures.outlinePt / 2);
    const markup = renderSlide(
      buildChain({
        shapes: [
          sp({
            rect: RECT,
            fill: '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>',
            line: LINE,
          }),
        ],
      }).slide,
      SIZE,
      { idPrefix: 'c' },
    );
    expect(markup).toContain(`stroke-width="${String(WIDTH)}"`);
    expect(markup).not.toContain('clip-rule="evenodd"');
  });

  it('paints a shape\'s algn="in" band inside its outline, with no clip either', () => {
    const inset = `<a:ln w="${String(WIDTH)}" algn="in"><a:solidFill><a:srgbClr val="FF00FF"/></a:solidFill></a:ln>`;
    const markup = renderSlide(
      buildChain({
        shapes: [
          sp({
            rect: RECT,
            fill: '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>',
            line: inset,
          }),
        ],
      }).slide,
      SIZE,
      { idPrefix: 'i' },
    );
    const [fill, band, ...others] = [...markup.matchAll(/<path [^>]*>/g)].map(([tag]) => tag);
    expect(others).toEqual([]);
    expect(fill).toContain('fill="#FFFFFF"');
    expect(band).toContain('fill="#FF00FF"');
    // Its corners are the outline's own and the outline a pen further in.
    const at = [...(band ?? '').matchAll(/[ML](\d+) (\d+)/g)].flatMap(([, x, y]) =>
      [x, y].map(Number),
    );
    expect(new Set(at)).toEqual(new Set([0, WIDTH, RECT.cx - WIDTH, RECT.cx]));
    expect(markup).not.toContain('clip');
  });
});

/* -------------------------------------------------------------------------- */

/**
 * The `a:blip` colour effects, as arithmetic rather than as markup.
 *
 * `blips.json` states the rules in words - duotone interpolates linearly
 * between two colours by the BT.709 luminance, `a:clrChange` matches a colour
 * exactly - so these evaluate the emitted filter and check it computes that.
 * Asserting the attribute text instead would have passed while both of these
 * were emitting a colour 255 times too dark. ADR 0038.
 */
describe('the blip colour effects, evaluated', () => {
  const BOX = { x: 0, y: 0, cx: 100, cy: 100 };
  const IMAGE = { bytes: new Uint8Array([0]), contentType: 'image/png' };

  function filterMarkup(effects: readonly BlipEffect[]): string {
    const defs = new Defs('b');
    blipPaint(
      {
        type: 'blip',
        embed: 'rId1',
        svgEmbed: null,
        part: 'ppt/slides/slide1.xml',
        srcRect: { l: 0, t: 0, r: 0, b: 0 },
        mode: { kind: 'stretch', fillRect: { l: 0, t: 0, r: 0, b: 0 } },
        effects,
        dpi: 0,
        rotWithShape: false,
      },
      {},
      BOX,
      defs,
      () => IMAGE,
      () => ({ widthPx: 32, heightPx: 32, dpi: 96 }),
      () => 'data:image/png;base64,AA==',
    );
    const node = defs.toNode();
    expect(node).not.toBeNull();
    return node === null ? '' : serializeSvg(node);
  }

  /** `slope` and `intercept` off one `feFunc`, which is what the filter runs. */
  function transfer(markup: string, channel: 'R' | 'G' | 'B'): [number, number] {
    const found = new RegExp(
      `<feFunc${channel} type="linear" slope="([-0-9.e]+)" intercept="([-0-9.e]+)"`,
    ).exec(markup);
    expect(found, `no linear feFunc${channel} in ${markup.slice(0, 200)}`).not.toBeNull();
    return [Number(found?.[1]), Number(found?.[2])];
  }

  const srgb = (hex: string): Color => ({ space: 'srgb', hex, transforms: [] });

  it('interpolates a duotone between its two colours, in 0..1 space', () => {
    // Black to FFC000, which is the pair `a03-fills-02` carries.
    const markup = filterMarkup([{ kind: 'duotone', from: srgb('000000'), to: srgb('FFC000') }]);

    // `feFunc` is evaluated as `slope * luma + intercept` on 0..1 channels, so
    // luma 0 must give the `from` colour and luma 1 the `to` colour.
    for (const [channel, level] of [
      ['R', 0xff],
      ['G', 0xc0],
      ['B', 0x00],
    ] as const) {
      const [slope, intercept] = transfer(markup, channel);
      expect(intercept * 255).toBeCloseTo(0, 6);
      // Within half a level: the attribute itself is written rounded.
      expect((slope * 1 + intercept) * 255).toBeCloseTo(level, 0);
    }
  });

  it('refutes the reading that divides the endpoints by 255 again', () => {
    const markup = filterMarkup([{ kind: 'duotone', from: srgb('000000'), to: srgb('FFC000') }]);
    const [slope] = transfer(markup, 'R');
    // The bug this test exists for: a slope of 1/255 renders the whole image
    // black, and every attribute in the filter still looks well formed.
    expect(slope).not.toBeCloseTo(1 / 255, 6);
    expect(slope).toBeCloseTo(1, 6);
  });

  it('matches a:clrChange at the source colour, not at level zero', () => {
    const markup = filterMarkup([
      { kind: 'clrChange', from: srgb('F1C40F'), to: srgb('000000'), useAlpha: true },
    ]);
    const table = /<feFuncR type="discrete" tableValues="([^"]+)"/.exec(markup)?.[1] ?? '';
    const ones = table.split(' ').flatMap((value, at) => (value === '1' ? [at] : []));
    // 0xF1 is 241; rounding a 0..1 channel instead lands on 0 or 1.
    expect(ones).toStrictEqual([0xf1]);
  });
});

/**
 * A shape's effects are a filter in points. Chromium rasterises a rotated filter at the
 * resolution of its user space: the same glow written in EMU took nine seconds a shape on
 * a 120-pixel thumbnail and thirty milliseconds in points (ADR 0054).
 */
describe('effects, in point space', () => {
  const GLOW_EMU = 76200;
  const GLOW =
    `<a:effectLst><a:glow rad="${String(GLOW_EMU)}"><a:srgbClr val="4472C4"><a:alpha val="40000"/>` +
    '</a:srgbClr></a:glow></a:effectLst>';
  const RECT = { x: 4572000, y: 2286000, cx: 3048000, cy: 2286000 };

  function glowed(rot: number): string {
    return renderSlide(
      buildChain({ shapes: [sp({ rect: RECT, rot, fill: SOLID('4472C4'), line: GLOW })] }).slide,
      SIZE,
      { idPrefix: 't' },
    );
  }

  it('writes the filter in points, inside a scale pair around the paths', () => {
    const markup = glowed(15);
    const box = { x: 0, y: 0, w: RECT.cx, h: RECT.cy };
    const graph = effectFilter(
      [{ kind: 'glow', rad: GLOW_EMU, color: { space: 'srgb', hex: '4472C4', transforms: [] } }],
      box,
      box,
      () => ({ css: '#4472C4', alpha: 0.4 }),
    );
    const room = filterRegion(graph, box);
    const spread = graph.find((step) => step.op === 'spread');
    if (spread === undefined) throw new Error('no spread');
    // A square and 1.6 deviations of a blur are the move `paint` asks for, 12700 times smaller.
    const moved =
      /operator="dilate" radius="([0-9.]+)"\/><feGaussianBlur [^>]*stdDeviation="([0-9.]+)"/;
    const [, square, deviation] = moved.exec(markup) ?? [];
    expect(Number(square) + 1.6 * Number(deviation)).toBeCloseTo(spread.by / 12700, 2);
    expect(markup).toContain(
      '<filter id="t-1" filterUnits="userSpaceOnUse" color-interpolation-filters="sRGB" ' +
        `x="${num(room.x / 12700)}"`,
    );
    const region = /<filter [^>]*width="([0-9.]+)"/.exec(markup);
    expect(Number(region?.[1])).toBeCloseTo(room.w / 12700, 3);
    const into = /transform="scale\(([0-9.]+)\)" filter="url\(#t-1\)"/.exec(markup);
    const outOf = /<g transform="scale\(([0-9.e-]+)\)"><path /.exec(markup);
    expect(into?.[1]).toBe('12700');
    expect(Number(into?.[1]) * Number(outOf?.[1])).toBeCloseTo(1, 12);
  });

  it('leaves a shape without effects alone', () => {
    const markup = renderSlide(
      buildChain({ shapes: [sp({ rect: RECT, rot: 15, fill: SOLID('4472C4') })] }).slide,
      SIZE,
      { idPrefix: 't' },
    );
    expect(markup).not.toContain('<filter');
    expect(markup).not.toContain('scale(12700)');
  });

  it('draws the glow beside the shape, and the shape where it was', async () => {
    const started = performance.now();
    const { rgb } = await rasterOf(glowed(15), 960, 540);
    // The centre is the fill; three points above the turned top edge is glow; the corner is not.
    const centre = rgb(480, 270);
    expect(Math.abs(centre[0] - 0x44) + Math.abs(centre[2] - 0xc4)).toBeLessThan(4);
    const above = rgb(480, 174);
    expect(above[2]).toBeGreaterThan(above[0] + 20);
    expect(rgb(2, 2)).toEqual([255, 255, 255]);
    expect(performance.now() - started).toBeLessThan(3000);
  });
});
