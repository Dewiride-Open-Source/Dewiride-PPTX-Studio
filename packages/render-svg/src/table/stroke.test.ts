/**
 * A table's borders against ordinary lines with the same pens, which C13 had PowerPoint draw; ADR
 * 0070 and ADR 0071.
 */

import { PRESET_DASH_NAMES } from '@pptx-studio/paint';
import { describe, expect, it } from 'vitest';

import { renderSlide, slideNode } from '../slide.js';
import { alike, FigureReader, flatEnd, type Figure } from '../testing/figures.js';
import { slideOf, tableFrameXml } from '../testing/sheet.js';
import { EMU_PER_POINT } from '../transform.js';

const SLIDE = { cx: 12192000, cy: 6858000 };
/** Where a line begins on the slide and how long it is, in EMU. */
const [X, Y, LENGTH] = [1270000, 2540000, 3822345];
const INK = '<a:solidFill><a:srgbClr val="336699"/></a:solidFill>';

/** A pen's attributes, and what it has after its fill. */
interface Pen {
  readonly attrs: string;
  readonly after: string;
}

/** A line across that falls so far. */
const lineXml = ({ attrs, after }: Pen, fall = 0): string =>
  '<p:sp><p:nvSpPr><p:cNvPr id="2" name="line"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>' +
  `<a:off x="${String(X)}" y="${String(Y)}"/><a:ext cx="${String(LENGTH)}" cy="${String(fall)}"/></a:xfrm>` +
  `<a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln ${attrs}>${INK}${after}</a:ln>` +
  '</p:spPr></p:sp>';

const HEIGHT = 370840;
/** A table of one cell. */
const tableXml = (properties: string, borders: string): string =>
  tableFrameXml(
    `<a:tbl><a:tblPr>${properties}</a:tblPr><a:tblGrid><a:gridCol w="${String(LENGTH)}"/></a:tblGrid>` +
      `<a:tr h="${String(HEIGHT)}"><a:tc><a:txBody><a:bodyPr/><a:p><a:endParaRPr sz="600"/></a:p></a:txBody>` +
      `<a:tcPr>${borders}</a:tcPr></a:tc></a:tr></a:tbl>`,
    [X, Y, LENGTH, HEIGHT],
  );

const none = (side: string): string => `<a:${side}><a:noFill/></a:${side}>`;
/** One with that pen along its top and no other. */
function borderXml({ attrs, after }: Pen): string {
  const top = `<a:lnT ${attrs}>${INK}${after}</a:lnT>`;
  return tableXml('', none('lnL') + none('lnR') + top + none('lnB'));
}
/** One with that pen from its top left corner to its bottom right one, and no border. */
const diagonalXml = ({ attrs, after }: Pen): string =>
  tableXml(
    '',
    ['lnL', 'lnR', 'lnT', 'lnB'].map(none).join('') +
      `<a:lnTlToBr ${attrs}>${INK}${after}</a:lnTlToBr>`,
  );

function figuresIn(
  xml: string,
  size: Partial<Record<'width' | 'height', number>> = {},
): readonly Figure[] {
  const { node } = slideNode(slideOf(xml), SLIDE, { idPrefix: 's', ...size });
  return new FigureReader(node, (end) => flatEnd(end, end.round ? end.half : 0)).figures(node);
}

describe("a border's pen", () => {
  const HEADS = [
    '',
    '<a:tailEnd type="triangle"/>',
    '<a:headEnd type="oval"/><a:tailEnd type="arrow"/>',
  ];
  const penned = (attrs: string): readonly Pen[] =>
    ['', ...PRESET_DASH_NAMES].flatMap((dash) =>
      HEADS.map((heads) => ({
        attrs: `w="38100" ${attrs}`,
        after: (dash === '' ? '' : `<a:prstDash val="${dash}"/>`) + heads,
      })),
    );

  it.each(
    ['flat', 'sq', 'rnd'].flatMap((cap) =>
      ['ctr', 'in'].map((algn) => `cap="${cap}" algn="${algn}"`),
    ),
  )("has the dashes and the heads of a line's: %s", (attrs) => {
    for (const pen of penned(attrs)) {
      const [line, border] = [figuresIn(lineXml(pen)), figuresIn(borderXml(pen))];
      expect(line.length, pen.after).toBeGreaterThan(0);
      expect(border, pen.after).toHaveLength(line.length);
      // A browser tells a point along a path in single precision, here to a quarter of an EMU.
      const missing = line.filter((one) => !border.some((other) => alike(one, other, 1 / 4)));
      expect(missing, pen.after).toEqual([]);
    }
  });

  it("has a line's open arrows on a diagonal of no width, and none on a border of none", () => {
    const pen: Pen = {
      attrs: 'w="0"',
      after: '<a:headEnd type="arrow"/><a:tailEnd type="arrow" w="lg" len="lg"/>',
    };
    const [line, diagonal] = [figuresIn(lineXml(pen, HEIGHT)), figuresIn(diagonalXml(pen))];
    // The line, and an arrow at each end of it: its point and its arms' two corners each.
    expect(diagonal.map(({ corners }) => corners.length)).toEqual([4, 5, 5]);
    expect(line).toHaveLength(3);
    diagonal.forEach((figure, i) => {
      expect(alike(figure, line[i] ?? figure, 1 / 4), String(i)).toBe(true);
    });
    expect(figuresIn(borderXml(pen))).toHaveLength(1);
  });

  it('draws nothing at a width below none, which PowerPoint refuses to open (ADR 0023)', () => {
    const inkedAt = (w: number): readonly number[] =>
      [borderXml, lineXml].map((xmlOf) => {
        const figures = figuresIn(xmlOf({ attrs: `w="${String(w)}"`, after: '' }));
        return figures.filter(({ ink }) => ink === '336699').length;
      });
    expect(inkedAt(1)).toEqual([1, 1]);
    expect(inkedAt(-1)).toEqual([0, 0]);
  });

  it('is one line a screen pixel wide where it has no width, whatever its rails', () => {
    for (const cmpd of ['sng', 'dbl', 'tri']) {
      const markup = renderSlide(
        slideOf(borderXml({ attrs: `w="0" cmpd="${cmpd}"`, after: '' })),
        SLIDE,
      );
      expect(markup.match(/<path /g), cmpd).toHaveLength(1);
      expect(markup).toContain('stroke-width="1" vector-effect="non-scaling-stroke"');
      expect(markup).toContain(` d="M0 0L${String(LENGTH)} 0"`);
    }
  });

  it('is a pixel wide where it is thinner: one across under an upright line, one down under a level', () => {
    const thin = (side: string): string => `<a:${side} w="3175">${INK}</a:${side}>`;
    const xml = tableXml('', thin('lnL') + none('lnR') + thin('lnT') + none('lnB'));
    // Stretched to twice its height, a slide has pixels a point across and half a point down.
    const sizes = figuresIn(xml, { width: 960, height: 1080 }).map(({ corners }) =>
      [0, 1].map((axis) => {
        const along = corners.map((corner) => corner[axis] ?? NaN);
        return (Math.max(...along) - Math.min(...along)) / EMU_PER_POINT;
      }),
    );
    // Its point's corners are half a sample on, of the 8 across a pixel and the 4 down (C12).
    const narrowest = sizes.map(([across = NaN, down = NaN]) =>
      across < down ? `${across.toFixed(4)} across` : `${down.toFixed(4)} down`,
    );
    expect(narrowest.toSorted()).toEqual([
      `${((1 + 1 / 8) / 2).toFixed(4)} down`,
      `${(1 + 1 / 16).toFixed(4)} across`,
    ]);
  });

  it("has the colour a table's style names where the theme's own line leaves it open", () => {
    const style = '{3C2FFA5D-87B4-456A-9821-1D502468CF0F}';
    const xml = tableXml(`<a:tableStyleId>${style}</a:tableStyleId>`, '');
    const inks = new Set(figuresIn(xml).map(({ ink }) => ink));
    // "Themed Style 1 - Accent 1", whose borders are the theme's first line in its first accent.
    expect(inks).toEqual(new Set(['4472C4']));
  });
});
