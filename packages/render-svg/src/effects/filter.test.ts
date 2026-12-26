/** The room of an effect's filter, against the same filter with room to spare. */

import { describe, expect, it } from 'vitest';

import { renderSlide } from '../slide.js';
import { apartOf, greysOf, rasterOf, type Raster } from '../testing/raster.js';
import { slideOf, tableFrameXml } from '../testing/sheet.js';
import { EMU_PER_POINT } from '../transform.js';

const SLIDE = { cx: 12192000, cy: 6858000 };
const emu = (points: number): string => String(Math.round(points * EMU_PER_POINT));

const BLACK = '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>';
const RED = '<a:srgbClr val="FF0000"/>';
const HARD = `<a:outerShdw blurRad="0" dist="${emu(24)}" dir="2700000">${RED}</a:outerShdw>`;
const EFFECTS: Readonly<Record<string, string>> = {
  'a hard shadow': HARD,
  'a soft shadow': `<a:outerShdw blurRad="${emu(6)}" dist="${emu(20)}" dir="9600000">${RED}</a:outerShdw>`,
  'a small shadow': `<a:outerShdw blurRad="0" dist="${emu(20)}" dir="0" sx="40000" sy="40000" algn="tl">${RED}</a:outerShdw>`,
  'a glow': `<a:glow rad="${emu(12)}">${RED}</a:glow>`,
  'a blur': `<a:blur rad="${emu(9)}"/>`,
  'soft edges': `<a:softEdge rad="${emu(5)}"/>`,
  'an inner shadow': `<a:innerShdw blurRad="${emu(8)}" dist="${emu(12)}" dir="13500000">${RED}</a:innerShdw>`,
};
const NO_LINE = '<a:ln><a:noFill/></a:ln>';
const pen = (points: number, more = '', attrs = ''): string =>
  `<a:ln w="${emu(points)}"${attrs}>${BLACK}${more}</a:ln>`;

const shape = (
  [preset, adjusted = '']: readonly [preset: string, adjusted?: string],
  line: string,
  effect: string,
  [w, h]: readonly [number, number] = [100.3, 60.7],
): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>' +
  `<a:xfrm><a:off x="${emu(200.15)}" y="${emu(150.35)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>` +
  `<a:prstGeom prst="${preset}"><a:avLst>${adjusted}</a:avLst></a:prstGeom>${BLACK}${line}` +
  `<a:effectLst>${effect}</a:effectLst></p:spPr></p:sp>`;

/** Points taken off each side of a filter's room, or more of it where they are under nothing. */
type Off = readonly [left: number, top: number, right: number, bottom: number];
const AS_IT_IS: Off = [0, 0, 0, 0];
const TO_SPARE: Off = [-200, -200, -200, -200];

const [WIDE, HIGH] = [960, 540];
/** The stretch of the slide that all of a drawing and its effect is in. */
const NEAR = [120, 80, 440, 320] as const;

/** A slide as it is painted with so much off its filter's room, and at no named scale where asked. */
async function painted(xml: string, off: Off, isAnyScale = false): Promise<Raster> {
  const options = { idPrefix: 'e', ...(isAnyScale ? {} : { width: WIDE }) };
  let filters = 0;
  const svg = renderSlide(slideOf(xml), SLIDE, options).replace(
    /(<filter [^>]*?)x="([^"]*)" y="([^"]*)" width="([^"]*)" height="([^"]*)"/g,
    (_, start: string, ...sides: string[]) => {
      filters += 1;
      const [x = NaN, y = NaN, w = NaN, h = NaN] = sides.map(Number);
      const [left, top, right, bottom] = off;
      const room = { x: x + left, y: y + top, width: w - left - right, height: h - top - bottom };
      const written = Object.entries(room).map(([name, value]) => `${name}="${String(value)}"`);
      return start + written.join(' ');
    },
  );
  if (filters !== 1) throw new Error(`${String(filters)} filters`);
  const [left, top, right, bottom] = NEAR;
  return isAnyScale ? rasterOf(svg, WIDE, HIGH) : rasterOf(svg, right - left, bottom - top, NEAR);
}

/**
 * How many pixels of two pictures are not the same. An edge on a pixel's own edge can put one shade of
 * itself into the next, which is no part of what is painted.
 */
function apart(one: Raster, other: Raster): number {
  const all = [0, 0, one.width, one.height] as const;
  return apartOf(greysOf(one, all), greysOf(other, all)).filter((off) => off > 1).length;
}

const head = (end: 'headEnd' | 'tailEnd', type: string): string =>
  `<a:${end} type="${type}" w="lg" len="lg"/>`;
const heads = (one: string, other: string): string => head('headEnd', one) + head('tailEnd', other);
const guide = (name: string, value: number): string =>
  `<a:gd name="${name}" fmla="val ${String(value)}"/>`;
const TAIL = guide('adj1', -90000) + guide('adj2', 90000);
const MITRE = '<a:miter lim="800000"/>';

const cell = (more: string): string =>
  `<a:tc><a:txBody><a:bodyPr/><a:p/></a:txBody><a:tcPr>${more}${BLACK}</a:tcPr></a:tc>`;
const sides = (more: string): string =>
  ['L', 'R', 'T', 'B'].map((side) => pen(14, more).replaceAll('a:ln', `a:ln${side}`)).join('');
const table = (effect: string, diagonal: string): string =>
  tableFrameXml(
    `<a:tbl><a:tblPr><a:effectLst>${effect}</a:effectLst></a:tblPr><a:tblGrid>` +
      `<a:gridCol w="${emu(60)}"/></a:tblGrid><a:tr h="${emu(40)}">${cell(sides('') + diagonal)}</a:tr></a:tbl>`,
    [2540000, 1905000, 762000, 508000],
  );

/** Drawings that reach out of their shape's box, each to a different side of it or in its own way. */
const DRAWINGS: Readonly<Record<string, string>> = {
  'a thick line': shape(['rect'], pen(20), HARD),
  'an inset line': shape(['rect'], pen(20, '', ' algn="in"'), HARD),
  'pointed corners': shape(['triangle'], pen(12, MITRE), HARD, [40, 90]),
  'corners cut off': shape(['triangle'], pen(12, '<a:miter lim="150000"/>'), HARD, [40, 90]),
  "a callout's tail": shape(['wedgeRectCallout', TAIL], pen(3), HARD),
  'heads that are filled': shape(['line'], pen(8, heads('diamond', 'stealth')), HARD, [100, 30]),
  'heads that are open': shape(['line'], pen(8, heads('arrow', 'arrow')), HARD, [100, 30]),
  'square ends': shape(['line'], pen(16, '', ' cap="sq"'), HARD, [90, 0]),
  'round ends': shape(['line'], pen(16, '', ' cap="rnd"'), HARD, [90, 0]),
  dashes: shape(['rect'], pen(12, '<a:prstDash val="dash"/>'), HARD),
  'round dashes': shape(['rect'], pen(12, '<a:prstDash val="sysDot"/>', ' cap="rnd"'), HARD),
  'a round shape': shape(['ellipse'], pen(9), HARD),
  'a table': table(HARD, ''),
  'a table with a diagonal': table(
    HARD,
    pen(9, heads('triangle', 'diamond')).replaceAll('a:ln', 'a:lnTlToBr'),
  ),
};

describe('the room of an effect', () => {
  it.each(Object.entries(EFFECTS))('is all that %s takes', async (_, effect) => {
    for (const line of [NO_LINE, pen(20)]) {
      const xml = shape(['rect'], line, effect);
      expect(apart(await painted(xml, AS_IT_IS), await painted(xml, TO_SPARE))).toBe(0);
    }
  });

  it.each(Object.entries(DRAWINGS))(
    'is all that a shadow of %s takes, and no more',
    async (_, xml) => {
      const whole = await painted(xml, TO_SPARE);
      expect(apart(await painted(xml, AS_IT_IS), whole)).toBe(0);
      const less = [0, 1, 2, 3].map((side) => AS_IT_IS.map((v, i) => (i === side ? 2 : v)));
      for (const off of less) {
        expect(apart(await painted(xml, off as unknown as Off), whole), off.join(' ')).not.toBe(0);
      }
    },
  );

  it.each(['cloudCallout', 'heart', 'moon', 'gear6', 'swooshArrow', 'leftCircularArrow', 'sun'])(
    'is all that a shadow of a %s takes',
    async (preset) => {
      const xml = shape([preset], pen(10, MITRE), HARD, [120, 90]);
      expect(apart(await painted(xml, AS_IT_IS), await painted(xml, TO_SPARE))).toBe(0);
    },
  );

  it('is all that a shadow of round heads takes', async () => {
    const xml = shape(['line'], pen(8, heads('oval', 'oval')), HARD, [100, 30]);
    expect(apart(await painted(xml, AS_IT_IS), await painted(xml, TO_SPARE))).toBe(0);
  });

  it('moves an edge by a square and a blur, of what is covered and cut where the edge comes to', () => {
    const stepsOf = (effect: string): readonly string[] =>
      renderSlide(slideOf(shape(['rect'], NO_LINE, effect)), SLIDE, { idPrefix: 'e' })
        .match(/<fe(?!MergeNode)[^>]*>/g)
        ?.slice(0, 4) ?? [];
    const cover = (source: string, result: string, above: string): string =>
      `<feColorMatrix in="${source}" result="${result}" type="matrix" ` +
      `values="0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 0 255 ${above}"/>`;
    const square = (operator: string, radius: string): string =>
      `<feMorphology in="e0a" result="e0b" operator="${operator}" radius="${radius}"/>`;
    const blur = (deviation: string): string =>
      `<feGaussianBlur in="e0b" result="e0c" stdDeviation="${deviation}"/>`;
    // 0.9 of 5 points in, and of half of 12 out: a fifth of it by the square, and 1.6 deviations.
    expect(stepsOf(EFFECTS['soft edges'] ?? '')).toEqual([
      cover('SourceGraphic', 'e0a', '-1'),
      square('erode', '0.9'),
      blur('2.25'),
      cover('e0c', 'e0', '-242.25'),
    ]);
    expect(stepsOf(EFFECTS['a glow'] ?? '')).toEqual([
      cover('SourceGraphic', 'e0a', '-1'),
      square('dilate', '1.08'),
      blur('2.7'),
      cover('e0c', 'e0', '-12.75'),
    ]);
  });

  it('is all that a line one pixel wide at any scale takes', async () => {
    const xml = shape(['rect'], pen(0), HARD);
    const [mine, whole] = [painted(xml, AS_IT_IS, true), painted(xml, TO_SPARE, true)];
    expect(apart(await mine, await whole)).toBe(0);
  });
});
