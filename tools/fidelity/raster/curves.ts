/**
 * What this machine's rasteriser makes of an arc.
 *
 * Chromium turns an SVG arc into curves with the C library's `tanf` and `atan2f`, so the same
 * markup in the same browser paints other edges on another release of the system. ADR 0065.
 */

import type { Page } from 'playwright';

/* As in `render.ts`: the body runs in Chromium, and `tools/` compiles without the DOM library. */
interface Ctx2D {
  drawImage(image: SheetImage, x: number, y: number): void;
  getImageData(x: number, y: number, w: number, h: number): { data: Uint8ClampedArray };
}
interface SheetImage {
  src: string;
  decode(): Promise<void>;
}
declare const OffscreenCanvas: new (
  width: number,
  height: number,
) => { getContext(id: '2d', options: { willReadFrequently: boolean }): Ctx2D | null };
declare const Image: new () => SheetImage;

const EMU_PER_PX = 12700;

/** Shapes along a side of the sheet, and the pixels each has to itself. */
const ACROSS = 40;
const CELL = 60;

export const SHEET_SIDE = ACROSS * CELL;

/**
 * 1600 round rectangles, every corner a different radius, written as the renderer writes one.
 *
 * Offset by part of a pixel, because it is rounding at an edge that a last-place change moves:
 * 34 of the 1600 differ between Ubuntu 24.04 and 26.04.
 */
export function curveSheet(): string {
  const width = (CELL - 4) * EMU_PER_PX;
  const height = CELL * 0.75 * EMU_PER_PX;
  const least = 2 * EMU_PER_PX;
  const shapes: string[] = [];
  for (let k = 0; k < ACROSS * ACROSS; k++) {
    const r = least + ((height / 2 - least) * k) / (ACROSS * ACROSS);
    const x = ((k % ACROSS) * CELL + 2) * EMU_PER_PX + 331;
    const y = (Math.floor(k / ACROSS) * CELL + 3) * EMU_PER_PX + 177;
    const arc = `A${String(r)} ${String(r)} 0 0 1`;
    shapes.push(
      `<path transform="translate(${String(x)} ${String(y)})" d="M0 ${String(r)}` +
        `${arc} ${String(r)} 0L${String(width - r)} 0` +
        `${arc} ${String(width)} ${String(r)}L${String(width)} ${String(height - r)}` +
        `${arc} ${String(width - r)} ${String(height)}L${String(r)} ${String(height)}` +
        `${arc} 0 ${String(height - r)}Z"/>`,
    );
  }
  const emu = String(SHEET_SIDE * EMU_PER_PX);
  const side = String(SHEET_SIDE);
  return (
    `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${emu} ${emu}" ` +
    `width="${side}" height="${side}">${shapes.join('')}</svg>`
  );
}

/** SHA-256 of the sheet's raster in this page, loaded from a `data:` URL because Gate 3 counts requests. */
export async function curvesDigest(page: Page): Promise<string> {
  return await page.evaluate(
    async ({ href, side }) => {
      const image = new Image();
      image.src = href;
      await image.decode();
      const context = new OffscreenCanvas(side, side).getContext('2d', {
        willReadFrequently: true,
      });
      if (context === null) throw new Error('no 2d context');
      context.drawImage(image, 0, 0);
      const pixels = context.getImageData(0, 0, side, side).data;
      const digest = await crypto.subtle.digest('SHA-256', new Uint8Array(pixels));
      return [...new Uint8Array(digest)].map((b) => b.toString(16).padStart(2, '0')).join('');
    },
    {
      href: `data:image/svg+xml;charset=utf-8,${encodeURIComponent(curveSheet())}`,
      side: SHEET_SIDE,
    },
  );
}
