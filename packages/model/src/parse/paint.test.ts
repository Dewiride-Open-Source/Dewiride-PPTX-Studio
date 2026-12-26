/**
 * A picture's fill and every effect, read whole: with all their attributes written, and with none,
 * where ECMA-376 §20.1.8 has a default for each.
 */

import { parseXmlString, type XElement } from '@pptx-studio/xml';
import { describe, expect, it } from 'vitest';

import { parseEffects, parseFill } from './paint.js';

const PART = '/ppt/slides/slide1.xml';
const BLACK = '<a:srgbClr val="000000"/>';
const WHITE = '<a:srgbClr val="FFFFFF"/>';
const black = { space: 'srgb', hex: '000000', transforms: [] };
const white = { space: 'srgb', hex: 'FFFFFF', transforms: [] };

const holding = (markup: string): XElement =>
  parseXmlString(
    '<p:spPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"' +
      ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"' +
      ` xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">${markup}</p:spPr>`,
  ).root;

const SHADOW = {
  written: 'blurRad="1" dist="2" dir="3" sx="4" sy="5" kx="6" ky="7" algn="tl" rotWithShape="0"',
  as: { blurRad: 1, dist: 2, dir: 3, sx: 4, sy: 5, kx: 6, ky: 7, algn: 'tl', rotWithShape: false },
  bare: {
    ...{ blurRad: 0, dist: 0, dir: 0, sx: 100000, sy: 100000, kx: 0, ky: 0 },
    ...{ algn: 'b', rotWithShape: true },
  },
};

const EFFECTS = [
  { kind: 'outerShdw', color: true, ...SHADOW },
  { kind: 'innerShdw', color: true, ...SHADOW },
  {
    kind: 'prstShdw',
    color: true,
    written: 'prst="shdw13" dist="2" dir="3"',
    as: { prst: 'shdw13', dist: 2, dir: 3 },
    bare: { prst: '', dist: 0, dir: 0 },
  },
  { kind: 'glow', color: true, written: 'rad="8"', as: { rad: 8 }, bare: { rad: 0 } },
  { kind: 'softEdge', color: false, written: 'rad="9"', as: { rad: 9 }, bare: { rad: 0 } },
  {
    kind: 'blur',
    color: false,
    written: 'rad="10" grow="0"',
    as: { rad: 10, grow: false },
    bare: { rad: 0, grow: true },
  },
  {
    kind: 'reflection',
    color: false,
    written: `${SHADOW.written} stA="8" stPos="9" endA="10" endPos="11" fadeDir="12"`,
    as: { ...SHADOW.as, stA: 8, stPos: 9, endA: 10, endPos: 11, fadeDir: 12 },
    bare: { ...SHADOW.bare, stA: 100000, stPos: 0, endA: 0, endPos: 100000, fadeDir: 5400000 },
  },
];

describe.each(EFFECTS)('a:$kind', ({ kind, color, written, as, bare }) => {
  const read = (attributes: string): unknown =>
    parseEffects(
      holding(
        `<a:effectLst><a:${kind} ${attributes}>${color ? BLACK : ''}</a:${kind}></a:effectLst>`,
      ),
      PART,
    );
  const whole = (values: object): object[] => [
    { kind, ...(color ? { color: black } : {}), ...values },
  ];

  it('is every attribute as written, and the default of each that is not', () => {
    expect(read(written)).toEqual(whole(as));
    expect(read('')).toEqual(whole(bare));
  });
});

describe('a:blipFill', () => {
  const read = (inner: string, attributes = '', effects = ''): unknown =>
    parseFill(
      holding(
        `<a:blipFill ${attributes}><a:blip r:embed="rId2">${effects}</a:blip>${inner}</a:blipFill>`,
      ),
      PART,
    );
  const whole = { l: 0, t: 0, r: 0, b: 0 };
  const plain = {
    ...{ type: 'blip', embed: 'rId2', svgEmbed: null, part: PART, srcRect: whole, effects: [] },
    ...{ mode: { kind: 'stretch', fillRect: whole }, dpi: 0, rotWithShape: true },
  };

  it('is stretched over all of the shape where nothing says how it is laid', () => {
    expect(read('')).toEqual(plain);
  });

  it('is every attribute as written, and the default of each that is not', () => {
    const crop = '<a:srcRect l="1" t="2" r="3" b="4"/>';
    expect(
      read(
        `${crop}<a:tile tx="5" ty="6" sx="7" sy="8" flip="xy" algn="ctr"/>`,
        'dpi="9" rotWithShape="0"',
      ),
    ).toEqual({
      ...plain,
      srcRect: { l: 1, t: 2, r: 3, b: 4 },
      mode: { kind: 'tile', tx: 5, ty: 6, sx: 7, sy: 8, flip: 'xy', algn: 'ctr' },
      dpi: 9,
      rotWithShape: false,
    });
    expect(read('<a:tile/>')).toEqual({
      ...plain,
      mode: { kind: 'tile', tx: 0, ty: 0, sx: 100000, sy: 100000, flip: 'none', algn: 'tl' },
    });
  });

  it("has its blip's colour effects in the order they are written", () => {
    const effects =
      `<a:clrChange useA="0"><a:clrFrom>${BLACK}</a:clrFrom><a:clrTo>${WHITE}</a:clrTo></a:clrChange>` +
      `<a:lum bright="1" contrast="2"/><a:grayscl/><a:biLevel thresh="3"/>` +
      `<a:duotone>${WHITE}${BLACK}</a:duotone><a:alphaModFix amt="4"/><a:lum/><a:alphaModFix/>`;
    expect(read('', '', effects)).toEqual({
      ...plain,
      effects: [
        { kind: 'clrChange', from: black, to: white, useAlpha: false },
        { kind: 'lum', bright: 1, contrast: 2 },
        { kind: 'grayscale' },
        { kind: 'biLevel', thresh: 3 },
        { kind: 'duotone', from: white, to: black },
        { kind: 'alphaModFix', amt: 4 },
        { kind: 'lum', bright: 0, contrast: 0 },
        { kind: 'alphaModFix', amt: 100000 },
      ],
    });
  });
});
