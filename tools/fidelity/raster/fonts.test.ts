/**
 * That a machine which cannot reproduce the baseline is refused, and told what moved.
 *
 * A changed environment reported as a changed render sends its reader to the renderer. ADR 0065.
 */

import { describe, expect, it } from 'vitest';

import { isFidelityError } from '../errors.ts';

import { curveSheet, SHEET_SIDE } from './curves.ts';
import { assertSameEnvironment, type Environment } from './fonts.ts';

const RECORDED: Environment = {
  envId: 'linux-x64',
  chromium: 'HeadlessChrome/153.0.8010.12',
  curvesSha256: 'a'.repeat(64),
  faces: [
    { family: 'Arial', available: true, advance: 755.9, coverageSha256: 'b'.repeat(64) },
    { family: 'Calibri', available: false, advance: 698, coverageSha256: 'c'.repeat(64) },
  ],
};

function codeOf(measured: Environment): string {
  try {
    assertSameEnvironment(measured, RECORDED);
  } catch (error) {
    return isFidelityError(error) ? error.code : 'not a FidelityError';
  }
  return 'accepted';
}

/** The recorded environment with one face changed. */
const withArial = (change: Partial<Environment['faces'][number]>): Environment => ({
  ...RECORDED,
  faces: RECORDED.faces.map((face) => (face.family === 'Arial' ? { ...face, ...change } : face)),
});

describe('a machine compared with the one a baseline was recorded on', () => {
  it('is accepted when nothing it measures has moved', () => {
    expect(codeOf(structuredClone(RECORDED))).toBe('accepted');
  });

  it('is refused by name for each thing that can move under an unchanged renderer', () => {
    expect(codeOf({ ...RECORDED, chromium: 'HeadlessChrome/154.0.0.0' })).toBe(
      'FID_BROWSER_CHANGED',
    );
    expect(codeOf({ ...RECORDED, curvesSha256: 'd'.repeat(64) })).toBe('FID_CURVES_CHANGED');
    expect(codeOf(withArial({ advance: 756 }))).toBe('FID_FONT_METRICS_CHANGED');
    expect(codeOf(withArial({ available: false }))).toBe('FID_FONT_METRICS_CHANGED');
    expect(codeOf(withArial({ coverageSha256: 'd'.repeat(64) }))).toBe('FID_FONT_COVERAGE_CHANGED');
  });

  it('is refused by a baseline that never recorded the arcs', () => {
    const { curvesSha256: _, ...before } = RECORDED;
    expect(() => {
      assertSameEnvironment(RECORDED, before as Environment);
    }).toThrow(/arcs/);
  });
});

describe('the sheet the arcs are read from', () => {
  // The corner's start, its two radii, then where the top and the right side end: width - r, height - r.
  const SHAPE =
    /translate\(([\d.]+) ([\d.]+)\)" d="M0 ([\d.]+)A([\d.]+) ([\d.]+) [^L]*L([\d.]+) 0A[^L]*L[\d.]+ ([\d.]+)A/g;
  const shapes = [...curveSheet().matchAll(SHAPE)].map((m) => {
    const [x = 0, y = 0, start = 0, rx = 0, ry = 0, acrossTop = 0, downSide = 0] = m
      .slice(1)
      .map(Number);
    return { x, y, start, rx, ry, right: x + acrossTop + rx, bottom: y + downSide + ry };
  });

  it('holds 1600 shapes, every one with a radius of its own', () => {
    expect(shapes).toHaveLength(1600);
    expect(new Set(shapes.map((s) => s.rx)).size).toBe(1600);
    for (const { start, rx, ry } of shapes) expect([rx, ry]).toEqual([start, start]);
  });

  it('keeps every shape inside its own cell, so one cannot hide another’s edge', () => {
    const cell = (SHEET_SIDE / 40) * 12700;
    shapes.forEach(({ x, y, right, bottom }, k) => {
      const own = [k % 40, Math.floor(k / 40)];
      expect([Math.floor(x / cell), Math.floor(y / cell)]).toEqual(own);
      expect([Math.floor(right / cell), Math.floor(bottom / cell)]).toEqual(own);
    });
  });
});
