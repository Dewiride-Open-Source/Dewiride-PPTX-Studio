/** A picture as this browser paints it on a white page, for the tests that read its pixels. */

export interface Raster {
  readonly width: number;
  readonly height: number;
  readonly rgb: (x: number, y: number) => readonly [number, number, number];
  /** How much of a pixel is inked, by its darkest channel: none for the page, 1 for black. */
  readonly ink: (x: number, y: number) => number;
}

/** A stretch of a picture, in its pixels. */
export type PixelBox = readonly [left: number, top: number, right: number, bottom: number];

/** A picture painted `width` by `height`, or the stretch of it in `box` painted that large. */
export async function rasterOf(
  svg: string,
  width: number,
  height: number,
  box?: PixelBox,
): Promise<Raster> {
  const image = new Image();
  const href = URL.createObjectURL(new Blob([svg], { type: 'image/svg+xml' }));
  image.src = href;
  await image.decode();
  const canvas = document.createElement('canvas');
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext('2d', { willReadFrequently: true });
  if (context === null) throw new Error('no 2d context');
  context.fillStyle = '#FFFFFF';
  context.fillRect(0, 0, width, height);
  if (box === undefined) context.drawImage(image, 0, 0, width, height);
  else {
    const [left, top, right, bottom] = box;
    context.drawImage(image, left, top, right - left, bottom - top, 0, 0, width, height);
  }
  URL.revokeObjectURL(href);
  const { data } = context.getImageData(0, 0, width, height);
  const rgb = (x: number, y: number): readonly [number, number, number] => {
    const at = (y * width + x) * 4;
    return [data[at] ?? NaN, data[at + 1] ?? NaN, data[at + 2] ?? NaN];
  };
  return { width, height, rgb, ink: (x, y) => 1 - Math.min(...rgb(x, y)) / 255 };
}

/** The greys of a box of a picture's pixels, row by row. */
export const greysOf = (
  picture: Raster,
  [left, top, right, bottom]: PixelBox,
): readonly number[] => {
  const across = right - left;
  return Array.from(
    { length: across * (bottom - top) },
    (_, i) => picture.rgb(left + (i % across), top + Math.floor(i / across))[2],
  );
};

/** How far each grey is off, of two pictures of the same pixels. */
export const apartOf = (one: readonly number[], other: readonly number[]): readonly number[] =>
  one.map((grey, i) => Math.abs(grey - (other[i] ?? NaN)));

/** The most any grey is off, of two pictures of the same pixels. */
export const furthest = (one: readonly number[], other: readonly number[]): number =>
  Math.max(...apartOf(one, other));
