'use client';

import { Baseline, PaintBucket, Pencil, Trash } from 'lucide-react';
import { useEffect, useRef, useState, type KeyboardEvent, type ReactNode } from 'react';

import type { Frame } from '@pptx-studio/render-svg';

const SWATCHES = [
  '#E8453C',
  '#D98A2B',
  '#F2C744',
  '#2FA869',
  '#0B62B0',
  '#7B1FA2',
  '#111111',
  '#FFFFFF',
];

/** The topmost point and the horizontal centre of a rotated frame, in EMU. */
function above(frame: Frame): { top: number; bottom: number; centre: number } {
  const cx = frame.x + frame.cx / 2;
  const cy = frame.y + frame.cy / 2;
  const angle = (frame.rot * Math.PI) / 180;
  const ys = [
    [-frame.cx / 2, -frame.cy / 2],
    [frame.cx / 2, -frame.cy / 2],
    [-frame.cx / 2, frame.cy / 2],
    [frame.cx / 2, frame.cy / 2],
  ].map(([x, y]) => cy + (x ?? 0) * Math.sin(angle) + (y ?? 0) * Math.cos(angle));
  return { top: Math.min(...ys), bottom: Math.max(...ys), centre: cx };
}

/** One colour a shape or a cell carries, as drawn, and why it cannot be changed when it cannot. */
export interface Colour {
  readonly value: string | null;
  readonly refused: string | null;
  /** A colour picked; `live` while the browser's own picker is open and may give another. */
  readonly onPick: (hex: string, live: boolean) => void;
  /** That picker has closed. */
  readonly onEnd: () => void;
}

export interface ToolbarProps {
  /** What the colours and the text are of, and the shape that Delete removes. */
  readonly name: string;
  readonly shape: string;
  readonly frame: Frame;
  /** EMU per stage pixel. */
  readonly unit: number;
  readonly stage: { readonly width: number; readonly height: number };
  readonly fill: Colour;
  readonly text: Colour;
  readonly textRefused: string | null;
  readonly onText: () => void;
  readonly onDelete: () => void;
}

const HEIGHT = 36;
const BUTTON =
  'inline-flex h-7 items-center gap-1.5 rounded-control px-2 text-[12px] text-fg hover:bg-sunken disabled:cursor-not-allowed disabled:opacity-40';

/** How high the swatches and the gap to their button are, in pixels. */
const SWATCHES_HEIGHT = 86;

interface SwatchesProps {
  readonly what: string;
  readonly name: string;
  readonly colour: Colour;
  /** Whether they are over their button, not under it. */
  readonly isAbove: boolean;
  readonly onClose: () => void;
}

/** The browser's own picker, whose `change` says it has closed; React's `onChange` is its `input`. */
function AnyColour({ label, colour }: { readonly label: string; readonly colour: Colour }) {
  const input = useRef<HTMLInputElement>(null);
  const onEnd = useRef(colour.onEnd);
  useEffect(() => {
    onEnd.current = colour.onEnd;
  }, [colour.onEnd]);
  useEffect(() => {
    const element = input.current;
    const end = (): void => onEnd.current();
    element?.addEventListener('change', end);
    return () => {
      element?.removeEventListener('change', end);
      end();
    };
  }, []);
  return (
    <input
      ref={input}
      type="color"
      aria-label={label}
      defaultValue={colour.value ?? '#0B62B0'}
      className="h-5 w-6 cursor-pointer border-0 bg-transparent p-0"
      onInput={(event) => colour.onPick(event.currentTarget.value, true)}
    />
  );
}

/** Eight swatches and the browser's own picker. */
function Swatches({ what, name, colour, isAbove, onClose }: SwatchesProps) {
  const current = colour.value?.toUpperCase() ?? null;
  return (
    <div
      role="group"
      aria-label={`${what} colours`}
      className={`absolute left-0 flex w-52 flex-wrap items-center gap-1.5 rounded-control border border-line-strong bg-surface p-2 shadow-panel ${isAbove ? 'bottom-full mb-1.5' : 'top-full mt-1.5'}`}
    >
      {SWATCHES.map((hex) => (
        <button
          key={hex}
          type="button"
          title={hex}
          aria-label={`${what} ${name} ${hex}`}
          aria-pressed={current === hex}
          onClick={() => {
            colour.onPick(hex, false);
            onClose();
          }}
          className={`h-7 w-7 rounded-control border ${current === hex ? 'border-accent ring-2 ring-accent/40' : 'border-line-strong'}`}
          style={{ background: hex }}
        />
      ))}
      <label className="ml-auto inline-flex h-7 cursor-pointer items-center gap-1.5 rounded-control border border-line-strong px-2 text-[12px] text-fg-muted hover:text-fg">
        Any
        <AnyColour label={`Any ${what.toLowerCase()} colour for ${name}`} colour={colour} />
      </label>
    </div>
  );
}

interface ColourButtonProps extends SwatchesProps {
  readonly icon: ReactNode;
  readonly open: boolean;
  readonly onToggle: () => void;
}

/** A labelled button carrying the colour as drawn, opening its swatches. */
function ColourButton({ icon, open, onToggle, ...swatches }: ColourButtonProps) {
  const { what, name, colour } = swatches;
  const label = colour.refused ?? `${what} colour of ${name}`;
  return (
    <div className="relative">
      <button
        type="button"
        title={colour.refused ?? `${what} colour`}
        aria-label={label}
        aria-expanded={open}
        disabled={colour.refused !== null}
        onClick={onToggle}
        className={BUTTON}
      >
        {icon}
        {what}
        <span
          className="h-3.5 w-3.5 rounded-sm border border-line-strong"
          style={{ background: colour.value ?? 'transparent' }}
        />
      </button>
      {open ? <Swatches {...swatches} /> : null}
    </div>
  );
}

/**
 * Four controls over the selected shape or cell: its fill, its text colour, its text, and delete.
 */
export function Toolbar({
  name,
  shape,
  frame,
  unit,
  stage,
  fill,
  text,
  textRefused,
  onText,
  onDelete,
}: ToolbarProps) {
  const [open, setOpen] = useState<'fill' | 'text' | null>(null);
  const root = useRef<HTMLDivElement>(null);
  const { top, bottom, centre } = above(frame);
  const gap = 10;
  const wanted = top / unit - HEIGHT - gap;
  const y = wanted >= 4 ? wanted : Math.min(bottom / unit + gap, stage.height - HEIGHT - 4);
  const x = Math.min(Math.max(centre / unit, 140), stage.width - 140);
  // What is outside the slide is cut off.
  const isAbove = y + HEIGHT + SWATCHES_HEIGHT > stage.height && y > SWATCHES_HEIGHT;

  useEffect(() => {
    if (open === null) return;
    const away = (event: PointerEvent): void => {
      if (root.current?.contains(event.target as Node) === false) setOpen(null);
    };
    window.addEventListener('pointerdown', away);
    return () => window.removeEventListener('pointerdown', away);
  }, [open]);

  const toggle = (which: 'fill' | 'text') => () => setOpen((was) => (was === which ? null : which));
  // The slide has the keys, which a control that unmounts under the focus would leave to nobody.
  const toSlide = (): void => root.current?.closest<HTMLElement>('.stage-surface')?.focus();
  const close = (): void => {
    setOpen(null);
    toSlide();
  };

  /** Escape goes one step out: of the swatches to their button, and of the toolbar to the slide. */
  const keys = (event: KeyboardEvent<HTMLDivElement>): void => {
    if (event.key !== 'Escape') return;
    event.stopPropagation();
    if (open === null) toSlide();
    else root.current?.querySelector<HTMLElement>('[aria-expanded="true"]')?.focus();
    setOpen(null);
  };

  return (
    <div
      ref={root}
      role="toolbar"
      aria-label={`Edit ${name}`}
      className="absolute z-10 flex -translate-x-1/2 items-center gap-0.5 rounded-control border border-line-strong bg-surface p-1 shadow-panel"
      style={{ left: x, top: y, height: HEIGHT }}
      onPointerDown={(event) => event.stopPropagation()}
      onKeyDown={keys}
    >
      <ColourButton
        what="Fill"
        name={name}
        colour={fill}
        icon={<PaintBucket size={15} aria-hidden />}
        open={open === 'fill'}
        isAbove={isAbove}
        onToggle={toggle('fill')}
        onClose={close}
      />
      <ColourButton
        what="Text"
        name={name}
        colour={text}
        icon={<Baseline size={15} aria-hidden />}
        open={open === 'text'}
        isAbove={isAbove}
        onToggle={toggle('text')}
        onClose={close}
      />
      <button
        type="button"
        title={textRefused ?? 'Edit the text (or double-click it)'}
        aria-label={textRefused ?? `Edit the text of ${name}`}
        disabled={textRefused !== null}
        onClick={onText}
        className={BUTTON}
      >
        <Pencil size={15} aria-hidden />
        Edit
      </button>
      <button
        type="button"
        title={name === shape ? 'Delete (Delete key)' : `Delete ${shape}`}
        aria-label={`Delete ${shape}`}
        onClick={onDelete}
        className="inline-flex h-7 items-center rounded-control px-2 text-[12px] text-fg hover:bg-bad/10 hover:text-bad"
      >
        <Trash size={15} aria-hidden />
      </button>
    </div>
  );
}
