/**
 * What Gate 3 checks, and what it refuses to let through.
 *
 * The gate's value is that each clause fails alone, so every function here is tried at its
 * near miss: a mask that would hide a real change, a rename that would touch the wrong id, a
 * request that is same-path on another origin, a verdict with one count off zero. ADR 0054.
 */

import { renderSlide } from '@pptx-studio/render-svg';
import { describe, expect, it } from 'vitest';

import effects from '../../corpus/ground-truth/effects.json' with { type: 'json' };
import curved from '../../corpus/ground-truth/line-ends/curved.json' with { type: 'json' };
import figures from '../../corpus/ground-truth/line-ends/figures.json' with { type: 'json' };
import inset from '../../corpus/ground-truth/line-ends/inset.json' with { type: 'json' };
import pictures from '../../corpus/ground-truth/line-ends/pixels.json' with { type: 'json' };
import thin from '../../corpus/ground-truth/line-ends/thin.json' with { type: 'json' };
import { slideOf } from '../../packages/render-svg/src/testing/sheet.ts';
import { quadrantPng } from '../corpus/tiers/a-generated/assets/png.ts';
import { FidelityError } from '../fidelity/errors.ts';

import {
  cellAt,
  classifyRequest,
  DISPLAY_RATIO,
  GATE_SLIDES,
  gateHolds,
  integerClip,
  invarianceOf,
  maskGrid,
  maskRootSize,
  maskZoom,
  renameIdPrefix,
  requestVerdict,
  STAGE_ZOOMS,
  STRIP_ZOOM,
  widthAt,
  zoomKey,
  type GateFacts,
} from './checks.ts';

const ORIGIN = 'http://127.0.0.1:5201';
const DECK = '/corpus/decks/a46-hundred-slides.pptx';

const SVG =
  '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 12192000 6858000" width="960" height="540">' +
  '<defs><clipPath id="slide3-1"><path d="M0 0H10V10H0Z"/></clipPath></defs>' +
  '<g data-shape="2"><path d="M0 0L100 0" stroke-width="12700" stroke-dasharray="50800 25400"/>' +
  '<path data-head="filled" d="M127000 0L0 63500L0 -63500Z" fill="#000" stroke="none"/>' +
  '<rect width="200" height="100" fill="url(#slide3-1)"/></g></svg>';

const SLIDE = { cx: 12192000, cy: 6858000 };
const IMAGE = { bytes: quadrantPng(), contentType: 'image/png' };

/** A measured drawing on a slide of a width, and of a height a display may round to a whole pixel. */
const drawn = (xml: string, width: number, height = (width * 9) / 16): string =>
  renderSlide(slideOf(xml), SLIDE, {
    idPrefix: 'z',
    width,
    height,
    text: false,
    media: () => IMAGE,
  });

/** The drawings that are not the one at 100 % at some zoom, and at which. */
const changing = (drawings: readonly { id: string; xml: string }[]): readonly string[] =>
  drawings.flatMap(({ id, xml }) => {
    const zooms = invarianceOf(
      [...STAGE_ZOOMS, STRIP_ZOOM].map((zoom) => ({
        zoom,
        masked: maskZoom(drawn(xml, widthAt(zoom))),
      })),
    );
    return zooms.length === 0 ? [] : [`${id} at ${zooms.join(', ')}`];
  });

describe('the zooms and their widths', () => {
  it('draws 100 % first, so every other zoom has something to be compared with', () => {
    expect(STAGE_ZOOMS[0]).toBe(1);
    expect(STAGE_ZOOMS).toContain(0.25);
    expect(STAGE_ZOOMS).toContain(4);
    expect(STRIP_ZOOM).toBe(0.125);
  });

  it('keys a zoomed digest by the width in pixels, which is what the oracle is exported at', () => {
    expect(widthAt(1)).toBe(960);
    expect(widthAt(0.125)).toBe(120);
    expect(widthAt(4)).toBe(3840);
    expect(zoomKey('a46-hundred-slides-07', 240)).toBe('a46-hundred-slides-07@240');
  });

  it('keeps every grid 120 cells wide, and refuses a width whose cell is not whole', () => {
    expect(cellAt(120)).toBe(1);
    expect(cellAt(240)).toBe(2);
    expect(cellAt(960)).toBe(8);
    expect(cellAt(3840)).toBe(32);
    expect(() => cellAt(1000)).toThrow(FidelityError);
    expect(() => cellAt(60)).toThrow(FidelityError);
  });
});

describe('the zoom mask', () => {
  it('drops the root size and blanks the attributes the stroke rule owns', () => {
    const masked = maskZoom(SVG);
    expect(masked).not.toContain('width="960"');
    expect(masked).not.toContain('height="540"');
    expect(masked).toContain('stroke-width="*"');
    expect(masked).toContain('stroke-dasharray="*"');
    // The viewBox, and the `<rect>`'s own width, are not the root's size and survive.
    expect(masked).toContain('viewBox="0 0 12192000 6858000"');
    expect(masked).toContain('<rect width="200" height="100"');
  });

  it('is the same for two zooms of one slide, and different for two slides', () => {
    const at4 = SVG.replace('width="960" height="540"', 'width="3840" height="2160"')
      .replace('stroke-width="12700"', 'stroke-width="6350"')
      .replace('stroke-dasharray="50800 25400"', 'stroke-dasharray="25400 12700"');
    expect(maskZoom(at4)).toBe(maskZoom(SVG));
    const moved = SVG.replace('M0 0L100 0', 'M0 0L101 0');
    expect(maskZoom(moved)).not.toBe(maskZoom(SVG));
  });

  it('lets a head grow with the pen, and nothing else about it change', () => {
    // The same head at a pen a quarter wider: every number scales, no command moves.
    const wider = SVG.replace('127000', '158750').replace(/63500/g, '79375');
    expect(maskZoom(wider)).toBe(maskZoom(SVG));
    // Another path is not the pen's to change, and nor are the head's outline, kind and paint.
    expect(maskZoom(SVG.replace('M0 0H10V10H0Z', 'M0 0H11V10H0Z'))).not.toBe(maskZoom(SVG));
    expect(maskZoom(SVG.replace('-63500Z', '-63500L31750 0Z'))).not.toBe(maskZoom(SVG));
    expect(maskZoom(SVG.replace('data-head="filled"', 'data-head="open"'))).not.toBe(maskZoom(SVG));
    expect(maskZoom(SVG.replace('fill="#000"', 'fill="#111"'))).not.toBe(maskZoom(SVG));
  });

  it('lets a node drawn for the device lie elsewhere, and only one that says it is', () => {
    const marked = SVG.replace('d="M0 0L100 0"', 'd="M0 0L100 0" data-device=""').replace(
      '<rect width',
      '<rect data-device="" x="1" y="2" width',
    );
    const elsewhere = marked
      .replace('M0 0L100 0', 'M6350 6350L6450 6350')
      .replace('x="1" y="2" width="200" height="100"', 'x="3" y="4" width="201" height="99"');
    expect(maskZoom(elsewhere)).toBe(maskZoom(marked));
    expect(maskZoom(elsewhere.replace(/ data-device=""/g, ''))).not.toBe(
      maskZoom(marked.replace(/ data-device=""/g, '')),
    );
    // What it is painted with is every zoom's.
    expect(maskZoom(marked.replace('url(#slide3-1)', 'url(#slide3-9)'))).not.toBe(maskZoom(marked));
  });

  it('lets a line have fewer dashes, and none under its heads, and nothing else be gone', () => {
    const line = (more: string): string =>
      `<path d="M0 0L10 0" fill="none" data-device="" stroke-width="3" stroke="#000"${more}/>`;
    const head = '<path d="M0 0L9 9Z" data-head="filled" fill="#000"/>';
    const slide = (nodes: string): string => maskGrid(SVG.replace('<rect', `${nodes}<rect`));
    const between = ' stroke-dasharray="4 3" stroke-dashoffset="7"';
    expect(slide(line('') + line(between))).toBe(slide(line('')));
    expect(slide(line('') + line(between) + head)).toBe(slide(head));
    expect(slide(line('') + head + head)).toBe(slide(head + head));
    // Two lines are not one, nor a line of another colour, nor one with no head to be under.
    expect(slide(line('') + line(''))).not.toBe(slide(line('')));
    expect(slide(line('') + line(between).replace('#000', '#111'))).not.toBe(slide(line('')));
    expect(slide(line(''))).not.toBe(slide(''));
    expect(slide(head + line(''))).not.toBe(slide(head));
    expect(slide(line('') + head)).not.toBe(slide(line('')));
  });

  it('lets a line be an outline where it is one pixel wide, of its own ink, and no other node be', () => {
    const pen = (width: string, ink: string): string =>
      `data-device="" stroke-linecap="butt" stroke-width="${width}" stroke="${ink}`;
    const outline = (more: string, device = pen('0', '#000')): string =>
      `<path d="M0 -1L9 -1L9 1L0 1Z" fill="#000"${more} ${device}"${more.replace('fill', 'stroke')}/>`;
    const stroke = (more = ''): string =>
      `<path d="M0 0L9 0" fill="none" ${pen('3', '#000')}"${more.replace('fill', 'stroke')}/>`;
    const slide = (node: string): string => maskZoom(SVG.replace('<rect', `${node}<rect`));
    const clear = ' fill-opacity="0.5"';
    expect(slide(outline(''))).toBe(slide(stroke()));
    expect(slide(outline(clear))).toBe(slide(stroke(clear)));
    // Neither another ink than its pen's, nor a pen that has a width, nor a node for every scale.
    const black = (node: string): number => slide(node).split('fill="#000"').length;
    expect(black(outline(''))).toBe(black(''));
    for (const other of [
      outline('', pen('0', '#111')),
      outline('', pen('3', '#000')),
      outline('', pen('0', '#000').replace('data-device="" ', '')),
      outline(clear).replace('stroke-opacity="0.5"', 'stroke-opacity="0.4"'),
    ]) {
      expect(black(other), other).toBe(black('') + 1);
    }
    // A strip's lines are as wide as the stage's, so what lies between them is no zoom.
    expect(maskGrid(SVG.replace('<rect', `${outline('')}<rect`))).not.toBe(
      maskGrid(SVG.replace('<rect', `${stroke()}<rect`)),
    );
  });

  it('finds every measured line to be one line at every zoom', () => {
    const lines = [
      ...[...figures.probes, ...pictures.pictures, ...thin.pictures],
      ...[...inset.pictures, ...curved.pictures],
    ];
    expect(lines.length).toBeGreaterThan(400);
    expect(changing(lines)).toEqual([]);
  });

  it('finds every measured effect to be one drawing at every zoom, and on rows of another height', () => {
    expect(effects.probes.length).toBeGreaterThan(200);
    expect(changing(effects.probes)).toEqual([]);
    const [at135, at136] = [135, 136].map((height) =>
      effects.probes.map(({ xml }) => maskRootSize(drawn(xml, 240, height))),
    );
    expect(at136?.map(maskGrid)).toEqual(at135?.map(maskGrid));
    // The room of a filter over lines on the device's pixels is where those are.
    const places = (svgs: readonly string[] | undefined): readonly unknown[] =>
      (svgs ?? []).map((svg) => svg.match(/<filter [^>]*>/g));
    expect(places(at136)).not.toEqual(places(at135));
  });

  it("lets a filter's room and a blur's window be as large as the pens in them, and no more", () => {
    const room = (width: string): string => `x="-1" y="-1" width="${width}" height="9"`;
    const filtered = (width: string, steps: string): string =>
      SVG.replace('<g ', `<defs><filter id="slide3-2" ${room(width)}>${steps}</filter></defs><g `);
    const blur = '<feGaussianBlur in="SourceGraphic" result="e1" stdDeviation="2"/>';
    const cut = (width: string): string => `${blur}<feFlood result="e2" ${room(width)}/>`;
    const one = filtered('10', cut('10'));
    for (const mask of [maskGrid, maskZoom]) {
      expect(mask(filtered('12', cut('12')))).toBe(mask(one));
      // Neither how much is blurred, nor whether it is cut, nor what a filter is laid on is the pen's.
      expect(mask(one.replace('stdDeviation="2"', 'stdDeviation="3"'))).not.toBe(mask(one));
      expect(mask(one.replace(` ${room('10')}/>`, '/>'))).not.toBe(mask(one));
      expect(mask(one.replace('<rect width="200"', '<rect width="201"'))).not.toBe(mask(one));
    }
  });

  it('lets a crisp path move half a device pixel with its pen, and nothing else move at all', () => {
    // An odd pen at 100 % is half of 1/2 pt on; at 200 % the pen is even and the shift is gone.
    const odd = SVG.replace(
      '<path d="M0 0L100 0"',
      '<path d="M0 0L100 0" shape-rendering="crispEdges" transform="translate(6350 6350)"',
    );
    const even = SVG.replace(
      '<path d="M0 0L100 0"',
      '<path d="M0 0L100 0" shape-rendering="crispEdges"',
    );
    expect(maskZoom(odd)).toBe(maskZoom(even));
    // Turned a quarter, the shift turns with it; the mask owns that too.
    const turned = odd.replace('translate(6350 6350)', 'translate(6350 -6350)');
    expect(maskZoom(turned)).toBe(maskZoom(even));
    // Whether the path is crisp is the geometry's, not the zoom's, and a translate on an
    // antialiased path or on a group is a shape moving.
    expect(maskZoom(even)).not.toBe(maskZoom(SVG));
    expect(
      maskZoom(
        SVG.replace(
          '<path d="M0 0L100 0"',
          '<path d="M0 0L100 0" transform="translate(6350 6350)"',
        ),
      ),
    ).not.toBe(maskZoom(SVG));
    expect(
      maskZoom(
        SVG.replace('<g data-shape="2">', '<g data-shape="2" transform="translate(6350 6350)">'),
      ),
    ).not.toBe(maskZoom(SVG));
  });

  it("lets a picture's border band be crisp at one zoom and not another, and no other path", () => {
    // A 1-pt border is a whole pixel at 100 % and a quarter of one at 25 %.
    const band = SVG.replace(
      '<path d="M0 0L100 0"',
      '<path d="M-6350 -6350H100V100H-6350Z" data-band="out"',
    );
    const crispBand = band.replace(
      'data-band="out"',
      'data-band="out" shape-rendering="crispEdges"',
    );
    expect(maskZoom(crispBand)).toBe(maskZoom(band));
    // The band's crispness is the mask's; any other path's is the geometry's.
    expect(
      maskZoom(
        SVG.replace('<path d="M0 0L100 0"', '<path d="M0 0L100 0" shape-rendering="crispEdges"'),
      ),
    ).not.toBe(maskZoom(SVG));
    // And a band that moves is still a shape moving, crisp or not.
    const moved = 'data-band="out" transform="translate(6350 6350)"';
    expect(maskZoom(band.replace('data-band="out"', moved))).not.toBe(maskZoom(band));
    expect(maskZoom(crispBand.replace('data-band="out"', moved))).not.toBe(maskZoom(band));
  });

  it('refuses anything that is not an <svg> root', () => {
    expect(() => maskZoom('<div/>')).toThrow(FidelityError);
    expect(() => maskGrid('<div/>')).toThrow(FidelityError);
    expect(() => maskRootSize('<div/>')).toThrow(FidelityError);
  });
});

describe('the display ratio', () => {
  it('is two, the ratio whose 100 % has the device pixels of 200 %', () => {
    expect(DISPLAY_RATIO).toBe(2);
    expect(widthAt(1) * DISPLAY_RATIO).toBe(widthAt(2));
  });

  it('masks the root size alone, so a stroke rounded to the wrong pixels still shows', () => {
    const bare = maskRootSize(SVG);
    expect(bare).not.toContain('width="960"');
    expect(bare).toContain('stroke-width="12700"');
    expect(bare).toContain('M127000 0L0 63500L0 -63500Z');
    expect(bare).toContain('<rect width="200" height="100"');
    const atTwo = SVG.replace('width="960" height="540"', 'width="1920" height="1080"');
    expect(maskRootSize(atTwo)).toBe(bare);
    const wrongPixels = SVG.replace('stroke-width="12700"', 'stroke-width="6350"');
    expect(maskRootSize(wrongPixels)).not.toBe(bare);
  });

  it('masks where lines lie for a thumbnail, whose rows are of another height, and still no pen', () => {
    // A line that runs into a head may be gone under it, so this one ends before something else.
    const placed = SVG.replace('d="M0 0L100 0"', 'd="M0 0L100 0" data-device=""').replace(
      '<path data-head',
      '<rect width="1"/><path data-head',
    );
    const lower = placed
      .replace('M0 0L100 0', 'M0 47L100 47')
      .replace('M127000 0L0 63500L0 -63500Z', 'M127000 47L0 63547L0 -63453Z');
    expect(maskRootSize(lower)).not.toBe(maskRootSize(placed));
    expect(maskGrid(lower)).toBe(maskGrid(placed));
    expect(maskGrid(maskRootSize(lower))).toBe(maskGrid(placed));
    expect(maskGrid(lower.replace(' data-device=""', ''))).not.toBe(
      maskGrid(placed.replace(' data-device=""', '')),
    );
    expect(maskGrid(placed.replace('stroke-width="12700"', 'stroke-width="6350"'))).not.toBe(
      maskGrid(placed),
    );
    expect(maskGrid(placed.replace('50800 25400', '50800 25401'))).not.toBe(maskGrid(placed));
  });
});

describe('the id rename', () => {
  it('renames ids, references and url(#…) on the prefix boundary only', () => {
    const svg =
      '<clipPath id="thumb3-1"/><use href="#thumb3-2"/><rect fill="url(#thumb3-1)"/>' +
      '<clipPath id="thumb30-1"/><rect fill="url(#thumb30-1)"/>';
    const renamed = renameIdPrefix(svg, 'thumb3', 'slide3');
    expect(renamed).toContain('id="slide3-1"');
    expect(renamed).toContain('href="#slide3-2"');
    expect(renamed).toContain('url(#slide3-1)');
    expect(renamed).toContain('id="thumb30-1"');
    expect(renamed).toContain('url(#thumb30-1)');
  });

  it('brings a thumbnail to the stage prefix so the mask can compare them', () => {
    const thumb = SVG.replace(/slide3-/g, 'thumb3-').replace(
      'width="960" height="540"',
      'width="120" height="68"',
    );
    expect(maskZoom(renameIdPrefix(thumb, 'thumb3', 'slide3'))).toBe(maskZoom(SVG));
  });
});

describe('invariance', () => {
  it('names the zooms whose masked SVG is not the one at 100 %', () => {
    expect(
      invarianceOf([
        { zoom: 1, masked: 'a' },
        { zoom: 0.25, masked: 'a' },
        { zoom: 2, masked: 'b' },
        { zoom: 0.125, masked: 'a' },
      ]),
    ).toEqual([2]);
  });

  it('refuses a set with no 100 % entry rather than declaring it invariant', () => {
    expect(() => invarianceOf([{ zoom: 2, masked: 'a' }])).toThrow(FidelityError);
  });
});

describe('the requests', () => {
  it('knows the page, its bundle and the deck, and nothing else', () => {
    expect(classifyRequest(`${ORIGIN}/`, ORIGIN, DECK)).toBe('static');
    expect(classifyRequest(`${ORIGIN}/dist/main.js`, ORIGIN, DECK)).toBe('static');
    expect(classifyRequest(`${ORIGIN}/dist/worker.js`, ORIGIN, DECK)).toBe('static');
    expect(classifyRequest(`${ORIGIN}${DECK}`, ORIGIN, DECK)).toBe('deck');
    expect(classifyRequest(`${ORIGIN}/corpus/decks/a01-minimal.pptx`, ORIGIN, DECK)).toBe('other');
    expect(classifyRequest(`${ORIGIN}/packages/text/dist/index.js`, ORIGIN, DECK)).toBe('other');
  });

  it('calls the same path on another origin an offender', () => {
    expect(classifyRequest(`https://example.invalid${DECK}`, ORIGIN, DECK)).toBe('other');
    expect(classifyRequest(`https://example.invalid/dist/main.js`, ORIGIN, DECK)).toBe('other');
    expect(classifyRequest('not a url', ORIGIN, DECK)).toBe('other');
  });

  it('counts, names offenders, and names anything after going offline whatever it was for', () => {
    const verdict = requestVerdict(
      [
        { url: `${ORIGIN}/`, afterOffline: false },
        { url: `${ORIGIN}${DECK}`, afterOffline: false },
        { url: 'https://fonts.example.invalid/x.woff2', afterOffline: false },
        { url: `${ORIGIN}${DECK}`, afterOffline: true },
      ],
      ORIGIN,
      DECK,
    );
    expect(verdict.total).toBe(4);
    expect(verdict.static).toBe(1);
    expect(verdict.deck).toBe(2);
    expect(verdict.other).toEqual(['https://fonts.example.invalid/x.woff2']);
    expect(verdict.afterOffline).toEqual([`${ORIGIN}${DECK}`]);
  });
});

describe('the verdict', () => {
  const holds: GateFacts = {
    slides: GATE_SLIDES,
    notDrawn: 0,
    pageErrors: 0,
    breaks: 0,
    changed: 0,
    vanished: 0,
    offenders: 0,
    afterOffline: 0,
    ratio: 0,
  };

  it('holds with a hundred slides and every count at zero', () => {
    expect(gateHolds(holds)).toBe(true);
    expect(gateHolds({ ...holds, slides: 101 })).toBe(true);
  });

  it('fails on each clause alone', () => {
    expect(gateHolds({ ...holds, slides: 99 })).toBe(false);
    for (const clause of Object.keys(holds) as (keyof GateFacts)[]) {
      if (clause === 'slides') continue;
      expect(gateHolds({ ...holds, [clause]: 1 }), clause).toBe(false);
    }
  });
});

describe('the clip', () => {
  it('takes a box on whole pixels and refuses one that is not', () => {
    const box = { x: 1, y: 1, width: 3840, height: 2160 };
    expect(integerClip(box, 'stage')).toEqual(box);
    expect(() => integerClip({ ...box, y: 817.1875 }, 'stage')).toThrow(FidelityError);
    expect(() => integerClip({ ...box, width: 120.5 }, 'thumb')).toThrow(FidelityError);
  });
});
