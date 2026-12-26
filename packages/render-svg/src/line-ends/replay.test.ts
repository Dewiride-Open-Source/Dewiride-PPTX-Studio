/** Every line C13 had PowerPoint paint, painted again from its markup; ADR 0071. */

import { describe, expect, it } from 'vitest';

import curved from '../../../../corpus/ground-truth/line-ends/curved.json' with { type: 'json' };
import measured from '../../../../corpus/ground-truth/line-ends/figures.json' with { type: 'json' };
import inset from '../../../../corpus/ground-truth/line-ends/inset.json' with { type: 'json' };
import pixels from '../../../../corpus/ground-truth/line-ends/pixels.json' with { type: 'json' };
import thin from '../../../../corpus/ground-truth/line-ends/thin.json' with { type: 'json' };
import type { SvgElement, SvgNode } from '../node.js';
import { slideNode } from '../slide.js';
import { FigureReader, flatEnd, placeOf, type Point, type StrokeEnd } from '../testing/figures.js';
import { tallyOf, type Finding } from '../testing/findings.js';
import { slideOf } from '../testing/sheet.js';
import { EMU_PER_POINT } from '../transform.js';

interface Probe {
  readonly id: string;
  readonly asks: string;
  readonly xml: string;
  /** Each figure by its corners' coordinates, in points from the shape's corner. */
  readonly painted: readonly (readonly number[])[];
}

const PROBES: readonly Probe[] = measured.probes;
const SLIDE = { cx: 12192000, cy: 6858000 };

/** The export draws on a 0.12 pt grid. */
const WITHIN = 0.13;
/** Under a triangle an arc's end is turned by the chords PowerPoint cuts the arc into. */
const withinOf = ({ id }: Probe, stroke: boolean): number =>
  stroke && id.startsWith('t-arc-triangle') ? 0.5 : WITHIN;

const isStealth = ({ xml }: Probe): boolean => xml.includes('type="stealth"');

const isElement = (node: SvgNode): node is SvgElement => node.kind === 'element';
const isHead = (node: SvgElement | undefined): boolean => node?.attrs['data-head'] !== undefined;

/** The corners a stroke's end has, and where a round one is furthest out. */
const cornersOf = (end: StrokeEnd): readonly Point[] => {
  const { at, out, half, round } = end;
  const tip: Point = [at[0] + out[0] * half, at[1] + out[1] * half];
  return [...flatEnd(end), ...(round ? [tip] : [])];
};

interface Drawn {
  readonly stroke: boolean;
  readonly corners: readonly Point[];
  /** Whether it has no corners but these, as an inset pen's band has none where nothing is round. */
  readonly whole: boolean;
}

/** What a probe's line is drawn as here, but for the plain strokes the fixture leaves out. */
function drawn(xml: string): Drawn[] {
  const { node } = slideNode(slideOf(xml), SLIDE, { idPrefix: 'e' });
  const reader = new FigureReader(node, cornersOf);
  const shapes = node.children.filter(isElement).filter(({ attrs }) => 'data-shape' in attrs);
  return shapes.flatMap(({ attrs: { transform }, children }) => {
    const place = placeOf(transform);
    const nodes = children.filter(isElement);
    const dashed = nodes.some(({ attrs }) => typeof attrs['stroke-dasharray'] === 'string');
    return nodes.flatMap((one, i): Drawn[] => {
      const { fill, stroke } = one.attrs;
      const band = !isHead(one) && stroke === 'none' && fill !== 'none';
      if (!isHead(one) && !band && !dashed && !isHead(nodes[i + 1])) return [];
      return reader.figures(one).map(({ corners }) => ({
        stroke: !isHead(one),
        corners: corners.map(place).map(([x, y]) => [x / EMU_PER_POINT, y / EMU_PER_POINT]),
        whole: band && !String(one.attrs['d']).includes('C'),
      }));
    });
  });
}

const pointsOf = (figure: readonly number[]): Point[] =>
  figure.flatMap((x, i): Point[] => (i % 2 === 0 ? [[x, figure[i + 1] ?? NaN]] : []));

/** A polygon of so few corners holds none but the ones a reading is sure of. */
const FEW = 5;

const isOnePoint = (figure: readonly Point[]): boolean =>
  figure.every(([x, y]) => x === figure[0]?.[0] && y === figure[0][1]);

/**
 * What was painted that can be seen, with a compound line's rails as one: a shape's are drawn as
 * one here (ADR 0023).
 */
function paintedOf({ xml, painted }: Probe): readonly Point[][] {
  const figures = painted.map(pointsOf).filter((figure) => !isOnePoint(figure));
  return xml.includes('cmpd="dbl"') ? [figures.slice(0, 2).flat(), ...figures.slice(2)] : figures;
}

/**
 * A line's dashes in the order PowerPoint painted them: its first and its last are drawn before the
 * others here.
 */
function inTheirOrder(mine: readonly Drawn[], theirs: readonly Point[][]): readonly Drawn[] {
  const off = ({ corners }: Drawn, seen: readonly Point[]): number =>
    Math.max(
      ...corners.map(([x, y]) => Math.min(...seen.map(([u, v]) => Math.hypot(x - u, y - v)))),
    );
  const left = [...mine];
  return theirs.flatMap((seen): Drawn[] => {
    // A line's dashes are drawn one after another, up to its head.
    const next = left.findIndex(({ stroke }) => !stroke);
    const strokes = next === 0 ? left.slice(0, 1) : left.slice(0, next === -1 ? left.length : next);
    const nearest = strokes.toSorted((a, b) => off(a, seen) - off(b, seen))[0];
    if (nearest === undefined) return [];
    left.splice(left.indexOf(nearest), 1);
    return [nearest];
  });
}

/** An outline's sides, from corner to corner. */
const sidesOf = (outline: readonly Point[]): readonly (readonly [from: Point, to: Point])[] =>
  outline.map((from, i) => [from, outline[(i + 1) % outline.length] ?? from]);

/**
 * Whether a point is in an outline, by how many of its sides are level with the point and past it.
 */
const isIn = ([x, y]: Point, outline: readonly Point[]): boolean =>
  sidesOf(outline).filter(
    ([[ax, ay], [bx, by]]) => ay <= y !== by <= y && ax + ((bx - ax) * (y - ay)) / (by - ay) > x,
  ).length %
    2 ===
  1;

/** How far a point is from the nearest side of an outline. */
const offSides = ([x, y]: Point, outline: readonly Point[]): number =>
  Math.min(
    ...sidesOf(outline).map(([[ax, ay], [bx, by]]) => {
      const [dx, dy] = [bx - ax, by - ay];
      const along = ((x - ax) * dx + (y - ay) * dy) / (dx * dx + dy * dy);
      const t = Math.max(0, Math.min(1, along));
      return Math.hypot(ax + t * dx - x, ay + t * dy - y);
    }),
  );

/** What of a probe is not drawn as PowerPoint draws it. */
function strayFrom(probe: Probe): string[] {
  const theirs = paintedOf(probe);
  const mine = inTheirOrder(drawn(probe.xml), theirs);
  if (mine.length !== theirs.length) {
    return [`${String(mine.length)} figures for ${String(theirs.length)}`];
  }
  // PowerPoint stops a line at a stealth's notch, where one here runs on out of sight.
  const notched = isStealth(probe) ? theirs.filter((_, i) => mine[i]?.stroke === false) : [];
  return theirs.flatMap((seen, i) => {
    const { stroke, corners, whole } = mine[i] as Drawn;
    const within = withinOf(probe, stroke);
    const among = ([x, y]: Point, points: readonly Point[]): boolean =>
      points.some(([u, v]) => Math.max(Math.abs(x - u), Math.abs(y - v)) <= within);
    const hidden = (corner: Point): boolean =>
      stroke && notched.some((outline) => isIn(corner, outline));
    const passed = (corner: Point): boolean =>
      stroke && notched.length > 0 && offSides(corner, corners) <= within;
    const stray = [
      ...corners.filter((corner) => !among(corner, seen) && !hidden(corner)),
      ...(seen.length > FEW && !whole
        ? []
        : seen.filter((corner) => !among(corner, corners) && !passed(corner))),
    ];
    return stray.map(([x, y]) => `figure ${String(i)} at ${x.toFixed(2)},${y.toFixed(2)}`);
  });
}

describe('how a line ends', () => {
  it.each([...new Set(PROBES.map(({ asks }) => asks))])(
    'is how PowerPoint ends every probe of "%s"',
    (question) => {
      const stray = PROBES.filter(({ asks }) => asks === question).flatMap((probe) =>
        strayFrom(probe).map((one) => `${probe.id}: ${one}`),
      );
      expect(stray).toEqual([]);
    },
  );

  it('is told from how every rival reading would end it', () => {
    const fixtures: readonly { readonly findings: readonly Finding[] }[] = [
      measured,
      pixels,
      thin,
      inset,
      curved,
    ];
    const findings = fixtures.flatMap((one) => one.findings);
    expect(tallyOf(findings)).toEqual({ questions: 29, rivals: 79, open: [] });
  });
});
