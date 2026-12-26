'use client';

import { useState } from 'react';

import {
  EMU_PER_POINT,
  LINE_END_SIZES,
  LINE_END_TYPES,
  PRESET_DASHES,
  PRESET_DASH_NAMES,
  dashArray,
  headPens,
  lineHead,
  type LineCap,
  type LineEndSize,
  type LineHead,
} from '@pptx-studio/paint';

import { Mono } from '@/design/code';
import { Segmented } from '@/design/segmented';
import { Slider } from '@/design/field';
import { Panel } from '@/design/panel';

const CAPS: readonly { value: LineCap; label: string }[] = [
  { value: 'flat', label: 'flat' },
  { value: 'sq', label: 'square' },
  { value: 'rnd', label: 'round' },
];
const INK = '#3b8fd4';

/** The eleven preset dashes under each cap, compensated the way PowerPoint paints them. */
function Dashes() {
  const [cap, setCap] = useState<LineCap>('flat');
  const [width, setWidth] = useState(3);
  return (
    <Panel
      title="Preset dashes"
      hint="A round cap lies inside its dash, so the array is a width shorter for it. A square one lengthens only the line's two ends."
      aside={<Segmented label="Line cap" size="sm" options={CAPS} value={cap} onChange={setCap} />}
    >
      <div className="flex flex-col gap-2 p-4">
        <div className="flex items-center gap-2 text-[12px] text-fg-muted">
          width
          <Slider
            ariaLabel="Stroke width"
            min={1}
            max={8}
            value={width}
            onChange={setWidth}
            format={(v) => `${String(v)} px`}
          />
        </div>
        {PRESET_DASH_NAMES.map((name) => {
          const segments = PRESET_DASHES[name] ?? [];
          const array = dashArray(segments, width, cap);
          const past = cap === 'sq' ? width / 2 : 0;
          return (
            <div key={name} className="flex items-center gap-3">
              <span className="w-24 shrink-0 font-mono text-[11px] text-fg-muted">{name}</span>
              <svg viewBox="0 0 240 12" className="h-3 flex-1" aria-hidden="true">
                <path
                  d={`M4 6H236${past === 0 ? '' : `M${String(4 - past)} 6H4`}`}
                  stroke={INK}
                  strokeWidth={width}
                  strokeLinecap={cap === 'rnd' ? 'round' : 'butt'}
                  strokeDasharray={array.join(' ')}
                />
              </svg>
              <Mono tone="dim">{array.map((n) => n.toFixed(1)).join(' ')}</Mono>
            </div>
          );
        })}
      </div>
    </Panel>
  );
}

/** Where the line in each box ends, and the head with it. */
const TIP = { x: 58, y: 12 };

/** One head on a line that ends at `TIP`, going right. */
function Head({ head }: { readonly head: LineHead }) {
  const { figure } = head;
  if (figure.kind === 'ellipse') {
    const [rx, ry] = [figure.along / EMU_PER_POINT, figure.across / EMU_PER_POINT];
    return <ellipse cx={TIP.x} cy={TIP.y} rx={rx} ry={ry} fill={INK} />;
  }
  const points = figure.corners
    .map(([back, side]) => [TIP.x - back / EMU_PER_POINT, TIP.y + side / EMU_PER_POINT].join(','))
    .join(' ');
  if (figure.kind === 'polygon') return <polygon points={points} fill={INK} />;
  return (
    <polyline
      points={points}
      fill="none"
      stroke={INK}
      strokeWidth={figure.width / EMU_PER_POINT}
      strokeLinecap="round"
      strokeLinejoin="miter"
      strokeMiterlimit={8}
    />
  );
}

/**
 * Every arrowhead at every size, from lineHead, each on a line cut as short as PowerPoint cuts it.
 */
function Arrowheads() {
  const [size, setSize] = useState<LineEndSize>('med');
  const strokeWidth = 2 * EMU_PER_POINT;
  const pens = headPens(strokeWidth, strokeWidth, null);
  return (
    <Panel
      title="Arrowheads"
      hint="lineHead gives a head's corners, and how far short of its end the line under it stops."
      aside={
        <Segmented
          label="Arrowhead size"
          size="sm"
          options={LINE_END_SIZES.map((value) => ({ value, label: value }))}
          value={size}
          onChange={setSize}
        />
      }
    >
      <div className="grid grid-cols-3 gap-3 p-4 sm:grid-cols-6">
        {LINE_END_TYPES.map((type) => {
          const head = lineHead({ type, w: size, len: size }, pens, strokeWidth);
          return (
            <div key={type} className="flex flex-col items-center gap-1">
              <svg viewBox="0 0 60 24" className="h-8 w-full" aria-hidden="true">
                <line
                  x1={2}
                  y1={TIP.y}
                  x2={TIP.x - (head?.cut ?? 0) / EMU_PER_POINT}
                  y2={TIP.y}
                  stroke={INK}
                  strokeWidth={strokeWidth / EMU_PER_POINT}
                />
                {head === null ? null : <Head head={head} />}
              </svg>
              <span className="font-mono text-[10px] text-fg-muted">{type}</span>
            </div>
          );
        })}
      </div>
    </Panel>
  );
}

export function Strokes() {
  return (
    <div className="grid gap-4 lg:grid-cols-2">
      <Dashes />
      <Arrowheads />
    </div>
  );
}
