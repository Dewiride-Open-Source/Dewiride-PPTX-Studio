/**
 * Experiment T15, step 3 - the same faces' boxes, as the browser that will draw them reports them.
 *
 * ```
 * node tools/ground-truth/text/line-spacing/measure-in-browser.ts <work-dir>
 * ```
 */

import { writeFileSync } from 'node:fs';
import { join } from 'node:path';

import { chromium } from 'playwright';

import { FACES, type Box } from './probes.ts';

interface Ctx2D {
  font: string;
  measureText(text: string): { fontBoundingBoxAscent: number; fontBoundingBoxDescent: number };
}
declare const OffscreenCanvas: new (w: number, h: number) => { getContext(id: '2d'): Ctx2D | null };

const dir = process.argv[2];
if (dir === undefined) {
  throw new Error('usage: tools/ground-truth/text/line-spacing/measure-in-browser.ts <dir>');
}

/** The largest size a canvas honours; the box is rounded to whole pixels at the size asked. */
const PX = 10000;

const browser = await chromium.launch();
const page = await browser.newPage();
const boxes = await page.evaluate(
  ({ faces, px }) => {
    const ctx = new OffscreenCanvas(1, 1).getContext('2d');
    if (ctx === null) throw new Error('no 2d context');
    return Object.fromEntries(
      faces.map((face) => {
        ctx.font = `${String(px)}px "${face}"`;
        const { fontBoundingBoxAscent, fontBoundingBoxDescent } = ctx.measureText('Hxg');
        return [face, { ascent: fontBoundingBoxAscent / px, descent: fontBoundingBoxDescent / px }];
      }),
    );
  },
  { faces: FACES, px: PX },
);
const chromiumVersion = browser.version();
await browser.close();
writeFileSync(
  join(dir, 'boxes.json'),
  JSON.stringify(
    { chromium: chromiumVersion, boxes: boxes satisfies Record<string, Box> },
    null,
    2,
  ),
);
console.log(`${String(FACES.length)} faces measured in Chromium ${chromiumVersion}`);
