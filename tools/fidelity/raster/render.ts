/**
 * A slide, and PowerPoint's picture of it, through the same rasteriser.
 *
 * Both sides are decoded by the same Chromium, through the same `<img>` and
 * `drawImage`, and reduced by the same injected `reduceRgba`. So there is no
 * second decode path to keep in agreement and no PNG decoder in this
 * repository at all. ADR 0035.
 */

import type { Page } from 'playwright';

import { boxOf, type PlacedBox, type ShapeBox } from '../blame.ts';
import { FidelityError } from '../errors.ts';
import { reduceRgba, type Grid } from '../metric/reduce.ts';

/*
 * The bodies of `page.evaluate` run in Chromium, not in Node, and `tools/` is
 * compiled with `types: ["node"]` and no DOM library. As in
 * `tools/ground-truth/render/transforms/verify-render.ts`, declare exactly the
 * surface these two functions use: narrow enough that a body which starts using
 * something else fails to compile instead of becoming `any`.
 */
interface Ctx2D {
  fillStyle: string;
  fillRect(x: number, y: number, w: number, h: number): void;
  drawImage(image: BrowserImage, x: number, y: number, w: number, h: number): void;
  getImageData(x: number, y: number, w: number, h: number): { data: Uint8ClampedArray };
}
interface Canvas {
  width: number;
  height: number;
  getContext(id: '2d', options?: { willReadFrequently: boolean }): Ctx2D | null;
}
interface BrowserImage {
  src: string;
  readonly naturalWidth: number;
  readonly naturalHeight: number;
  decode(): Promise<void>;
}
declare const document: { createElement(tag: 'canvas'): Canvas };
declare const Image: new () => BrowserImage;

/** The side of one luma cell, in raster pixels. */
export const CELL = 8;

/** Every slide is drawn this wide, whatever its aspect. */
export const RASTER_WIDTH = 960;

export interface Geometry {
  /** What the SVG is asked to draw at, which is its own aspect. */
  readonly drawWidth: number;
  readonly drawHeight: number;
  /** The canvas, grown to whole cells and filled white behind the slide. */
  readonly padWidth: number;
  readonly padHeight: number;
  /** The side of one cell, in raster pixels. */
  readonly cell: number;
}

/** The width a slide is drawn at and the cell it is reduced by: 960 and 8, unless a zoom says otherwise. */
export interface RasterAt {
  readonly width: number;
  readonly cell: number;
}

export const STANDARD_RASTER: RasterAt = { width: RASTER_WIDTH, cell: CELL };

/**
 * The raster a slide of this shape is compared at.
 *
 * The width is fixed and the height follows the slide, so a 4:3 deck is not
 * squashed into a 16:9 frame; the canvas is then grown to whole cells, because
 * a partial cell would average over pixels that do not exist.
 */
export function geometryOf(cx: number, cy: number, at: RasterAt = STANDARD_RASTER): Geometry {
  if (!(cx > 0) || !(cy > 0)) {
    throw new FidelityError('FID_RASTER_GEOMETRY', `slide is ${String(cx)} by ${String(cy)} EMU`);
  }
  if (!Number.isInteger(at.width) || at.width < 1 || !Number.isInteger(at.cell) || at.cell < 1) {
    throw new FidelityError(
      'FID_RASTER_GEOMETRY',
      `${String(at.width)} px wide in ${String(at.cell)} px cells is not a raster`,
    );
  }
  const drawHeight = Math.round((at.width * cy) / cx);
  return {
    drawWidth: at.width,
    drawHeight,
    padWidth: Math.ceil(at.width / at.cell) * at.cell,
    padHeight: Math.ceil(drawHeight / at.cell) * at.cell,
    cell: at.cell,
  };
}

/** A shape as `layoutSlide` places it: slide EMU, and an unrotated extent. */
interface PlacedProbe {
  readonly shape: { readonly cNvPrId: number; readonly name: string };
  readonly frame: {
    readonly x: number;
    readonly y: number;
    readonly cx: number;
    readonly cy: number;
    /** Degrees, clockwise, normalised to `[0, 360)`. */
    readonly rot: number;
  };
}

/** What the harness page exposes on `globalThis.pptx`, as narrowly as it is used. */
interface PptxApi {
  readonly opc: {
    readonly PartStore: {
      open: (bytes: Uint8Array) => {
        relationships: (part: string) => { targetOf: (id: string) => string | undefined };
        read: (part: string) => Uint8Array;
        contentTypeOf: (part: string) => string | undefined;
      };
    };
  };
  readonly model: {
    loadDocument: (store: unknown) => {
      slides: readonly { readonly partName: string }[];
      slideSize: { cx: number; cy: number };
      defaultTextStyle: unknown;
    };
  };
  readonly rsvg: {
    mediaFromStore: (store: unknown) => unknown;
    slideNode: (
      sheet: unknown,
      size: unknown,
      options: unknown,
    ) => { readonly node: unknown; readonly placed: readonly PlacedProbe[] };
    serializeSvg: (node: unknown) => string;
    flatten: (placed: readonly PlacedProbe[]) => readonly PlacedProbe[];
  };
}

export interface DrawnSlide {
  readonly markup: string;
  /** The height the SVG was asked for, from the deck's own aspect ratio. */
  readonly drawHeight: number;
  readonly partName: string;
  /** Every shape drawn, in paint order, scaled to raster pixels. */
  readonly shapes: readonly PlacedBox[];
}

/** A deck the page has opened once, kept for the run. */
interface LoadedDeck {
  readonly store: ReturnType<PptxApi['opc']['PartStore']['open']>;
  readonly document: ReturnType<PptxApi['model']['loadDocument']>;
}

/** The shape `drawSlide` has once it is a property of the page's `globalThis`. */
type DrawSlide = (input: { url: string; index: number; width: number }) => Promise<DrawnSlide>;

/**
 * One slide, as the SVG our renderer emits for it.
 *
 * Written with no captured scope so `injectHarness` can stringify it into the
 * page, where it is the single path from a package to markup: the raster, the
 * digest and Gate 2's picture are all this one call. ADR 0038.
 */
export async function drawSlide(input: {
  url: string;
  index: number;
  width: number;
}): Promise<DrawnSlide> {
  const api = (globalThis as unknown as { pptx: unknown }).pptx as PptxApi;
  // One load per deck per run: a hundred-slide deck is not parsed a hundred times.
  const page = globalThis as unknown as { pptxLoaded?: Map<string, LoadedDeck> };
  const loaded = (page.pptxLoaded ??= new Map<string, LoadedDeck>());
  let deck = loaded.get(input.url);
  if (deck === undefined) {
    const bytes = new Uint8Array(await (await fetch(input.url)).arrayBuffer());
    const store = api.opc.PartStore.open(bytes);
    deck = { store, document: api.model.loadDocument(store) };
    loaded.set(input.url, deck);
  }
  const store = deck.store;
  const document_ = deck.document;
  const size = document_.slideSize;
  const drawHeight = Math.round((input.width * size.cy) / size.cx);

  const sheet = document_.slides[input.index];
  if (sheet === undefined) throw new Error(`no slide ${String(input.index)}`);
  const drawn = api.rsvg.slideNode(sheet, size, {
    width: input.width,
    height: drawHeight,
    idPrefix: `s${String(input.index)}`,
    media: api.rsvg.mediaFromStore(store),
    text: { defaultTextStyle: document_.defaultTextStyle },
  });

  // Scaled here and turned into a box in `boxOf`, which is testable: this
  // body is stringified into the page and can hold no arithmetic worth a test.
  const scale = input.width / size.cx;
  const shapes = api.rsvg.flatten(drawn.placed).map((placed) => ({
    id: placed.shape.cNvPrId,
    name: placed.shape.name,
    x: placed.frame.x * scale,
    y: placed.frame.y * scale,
    cx: placed.frame.cx * scale,
    cy: placed.frame.cy * scale,
    rot: placed.frame.rot,
  }));

  const markup = api.rsvg.serializeSvg(drawn.node);
  return { markup, drawHeight, partName: sheet.partName, shapes };
}

/**
 * Install the reduction and the renderer in the page, as the source Node runs.
 *
 * A script tag rather than `new Function`: the source crossing into the page is
 * this module's own compiled functions and nothing else, so there is no string
 * here that anything outside the repository could reach.
 */
export async function injectHarness(page: Page): Promise<void> {
  await injectReduce(page);
  await page.addScriptTag({ content: `globalThis.drawSlide = ${drawSlide.toString()};` });
}

/** The reduction alone, for a page that draws by itself and is only asked to score. */
export async function injectReduce(page: Page): Promise<void> {
  await page.addScriptTag({ content: `globalThis.reduce = ${reduceRgba.toString()};` });
}

export interface SlideRaster {
  readonly grid: Grid;
  /** SHA-256 of the padded RGBA, which is what the gate compares. */
  readonly rasterSha256: string;
  /** SHA-256 of the SVG source, which localises a change to markup or paint. */
  readonly svgSha256: string;
  /** The CSS families this slide was drawn in, taken from the markup itself. */
  readonly families: readonly string[];
  /** Every shape drawn, in paint order, boxed in raster pixels. */
  readonly shapes: readonly ShapeBox[];
  readonly geometry: Geometry;
}

/**
 * Draw one slide and reduce it.
 *
 * The digest is taken inside the page: shipping eight million bytes per slide
 * over the debugging protocol is what made an earlier version of this idea take
 * longer than ten minutes on fifty decks.
 */
export async function renderSlide(
  page: Page,
  deckUrl: string,
  slideIndex: number,
): Promise<SlideRaster> {
  const result = await page.evaluate(
    async ({ url, index, cell, width }) => {
      const draw = (globalThis as unknown as { drawSlide: DrawSlide }).drawSlide;
      const reduce = (globalThis as unknown as { reduce: (input: unknown) => unknown }).reduce;

      const drawn = await draw({ url, index, width });
      const markup = drawn.markup;
      const drawHeight = drawn.drawHeight;
      const shapes = drawn.shapes;
      const padWidth = Math.ceil(width / cell) * cell;
      const padHeight = Math.ceil(drawHeight / cell) * cell;

      const image = new Image();
      // A blob rather than a data URI: `encodeURIComponent` throws on a lone
      // surrogate, which is a property of the escape and not of the markup.
      const blob = new Blob([markup], { type: 'image/svg+xml' });
      const href = URL.createObjectURL(blob);
      image.src = href;
      await image.decode();
      const natural = { width: image.naturalWidth, height: image.naturalHeight };

      const canvas = document.createElement('canvas');
      canvas.width = padWidth;
      canvas.height = padHeight;
      const context = canvas.getContext('2d', { willReadFrequently: true });
      if (context === null) throw new Error('no 2d context');
      context.fillStyle = '#FFFFFF';
      context.fillRect(0, 0, padWidth, padHeight);
      context.drawImage(image, 0, 0, width, drawHeight);
      URL.revokeObjectURL(href);

      const pixels = context.getImageData(0, 0, padWidth, padHeight).data;
      const hex = async (buffer: ArrayBufferView | ArrayBuffer): Promise<string> =>
        [...new Uint8Array(await crypto.subtle.digest('SHA-256', buffer as ArrayBuffer))]
          .map((b) => b.toString(16).padStart(2, '0'))
          .join('');

      // The first family of each stack, which is the face the run asked for;
      // what it falls back to is the environment probe's question, not this one.
      const families = new Set<string>();
      for (const match of markup.matchAll(/font-family="([^"]*)"/g)) {
        const first = (match[1] ?? '').split(',')[0] ?? '';
        const name = first
          .trim()
          .replace(/^&quot;|&quot;$/g, '')
          .replace(/^'|'$/g, '');
        if (name.length > 0) families.add(name);
      }

      return {
        grid: reduce({ data: pixels, width: padWidth, height: padHeight, cell }),
        rasterSha256: await hex(pixels),
        svgSha256: await hex(new TextEncoder().encode(markup)),
        families: [...families],
        shapes,
        natural,
        drawHeight,
      };
    },
    { url: deckUrl, index: slideIndex, cell: CELL, width: RASTER_WIDTH },
  );

  const geometry: Geometry = {
    drawWidth: RASTER_WIDTH,
    drawHeight: result.drawHeight,
    padWidth: Math.ceil(RASTER_WIDTH / CELL) * CELL,
    padHeight: Math.ceil(result.drawHeight / CELL) * CELL,
    cell: CELL,
  };
  if (
    result.natural.width !== geometry.drawWidth ||
    result.natural.height !== geometry.drawHeight
  ) {
    throw new FidelityError(
      'FID_SVG_INTRINSIC_SIZE',
      `the SVG is intrinsically ${String(result.natural.width)}x${String(result.natural.height)}, ` +
        `not the ${String(geometry.drawWidth)}x${String(geometry.drawHeight)} it was asked for`,
      deckUrl,
    );
  }

  return {
    grid: result.grid as Grid,
    rasterSha256: result.rasterSha256,
    svgSha256: result.svgSha256,
    families: result.families,
    shapes: result.shapes.map((placed) => boxOf(placed)),
    geometry,
  };
}

/**
 * The SVG itself, for a report that shows the slide rather than scoring it.
 *
 * Shipped over the protocol whole, which `renderSlide` deliberately does not
 * do: at a hundred kilobytes a slide that is affordable for a gate's dozen and
 * not for the corpus.
 */
export async function slideMarkup(
  page: Page,
  deckUrl: string,
  slideIndex: number,
): Promise<DrawnSlide> {
  return await page.evaluate(
    async ({ url, index, width }) => {
      const draw = (globalThis as unknown as { drawSlide: DrawSlide }).drawSlide;
      return await draw({ url, index, width });
    },
    { url: deckUrl, index: slideIndex, width: RASTER_WIDTH },
  );
}

/** PowerPoint's PNG, decoded and reduced by the same code path as our SVG. */
export async function oracleGrid(
  page: Page,
  pngUrl: string,
  geometry: Geometry,
): Promise<{ grid: Grid; rasterSha256: string; natural: { width: number; height: number } }> {
  const result = await page.evaluate(
    async ({ url, cell, geo }) => {
      const reduce = (globalThis as unknown as { reduce: (input: unknown) => unknown }).reduce;
      const image = new Image();
      image.src = url;
      await image.decode();
      const canvas = document.createElement('canvas');
      canvas.width = geo.padWidth;
      canvas.height = geo.padHeight;
      const context = canvas.getContext('2d', { willReadFrequently: true });
      if (context === null) throw new Error('no 2d context');
      context.fillStyle = '#FFFFFF';
      context.fillRect(0, 0, geo.padWidth, geo.padHeight);
      context.drawImage(image, 0, 0, geo.drawWidth, geo.drawHeight);
      const pixels = context.getImageData(0, 0, geo.padWidth, geo.padHeight).data;
      const digest = await crypto.subtle.digest('SHA-256', new Uint8Array(pixels));
      return {
        grid: reduce({ data: pixels, width: geo.padWidth, height: geo.padHeight, cell }),
        rasterSha256: [...new Uint8Array(digest)]
          .map((b) => b.toString(16).padStart(2, '0'))
          .join(''),
        natural: { width: image.naturalWidth, height: image.naturalHeight },
      };
    },
    { url: pngUrl, cell: geometry.cell, geo: geometry },
  );
  return { grid: result.grid as Grid, rasterSha256: result.rasterSha256, natural: result.natural };
}
