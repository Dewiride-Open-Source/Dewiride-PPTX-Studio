import zoom from '../../../../corpus/ground-truth/zoom.json' with { type: 'json' };

/** F2's measure of one probe at one export width, in pixels of that export. */
export interface ZoomMeasure {
  readonly inkPx?: number;
  readonly periodPx?: number | null;
  readonly coverage?: number;
  readonly boxH?: number;
}

export interface ZoomCase {
  readonly id: string;
  readonly widthPt: number;
  /** Device pixels to the point. */
  readonly scale: number;
  readonly seen: ZoomMeasure;
}

/** Every F2 case of a family: the probe, its device scale, and what PowerPoint drew. */
export function zoomCases(family: string): ZoomCase[] {
  const measured = zoom.measured as Record<string, Record<string, ZoomMeasure>>;
  return zoom.probes
    .filter((probe) => probe.family === family)
    .flatMap(({ id, widthPt }) =>
      zoom.widths.flatMap((width): ZoomCase[] => {
        const seen = measured[id]?.[String(width)];
        if (seen === undefined) return [];
        return [{ id, widthPt: widthPt ?? 0, scale: width / zoom.slide.w, seen }];
      }),
    );
}
