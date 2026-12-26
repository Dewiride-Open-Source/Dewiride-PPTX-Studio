'use client';

import {
  useEffect,
  useMemo,
  useRef,
  type KeyboardEvent,
  type MouseEvent as ReactMouseEvent,
  type ReactNode,
} from 'react';

import type { Sheet } from '@pptx-studio/model';
import {
  flatten,
  serializeSvg,
  shapeOverlay,
  slideNode,
  type Frame,
  type MediaResolver,
  type Placed,
  type SlideSize,
  type TextEngine,
} from '@pptx-studio/render-svg';

import { graphicKind } from './edits/locate.ts';
import { ARROWS, characterOf } from './keys.ts';
import {
  cellAfter,
  cellBeside,
  cellFrame,
  cellUnder,
  nameOf,
  targetAt,
  type Place,
  type Target,
} from './target.ts';
import { drawnText, type Opening } from './text-box';

export interface StageContent {
  readonly svg: string;
  readonly placed: readonly Placed[];
  readonly error: string | null;
}

const EMPTY: StageContent = { svg: '', placed: [], error: null };

/** The sheet drawn once as a string, with every shape flattened out for hit-testing. */
export function useStage(
  sheet: Sheet | undefined,
  size: SlideSize | undefined,
  text: TextEngine | null,
  idPrefix: string,
  media: MediaResolver | undefined,
): StageContent {
  return useMemo(() => {
    if (sheet === undefined || size === undefined || text === null || media === undefined)
      return EMPTY;
    try {
      const { node, placed } = slideNode(sheet, size, { idPrefix, media, text });
      return { svg: serializeSvg(node), placed: flatten(placed), error: null };
    } catch (cause) {
      return { svg: '', placed: [], error: cause instanceof Error ? cause.message : String(cause) };
    }
  }, [sheet, size, text, idPrefix, media]);
}

/** What a click landed on: the slide's own, or furniture the layout or master draws. */
export interface Hit {
  readonly target: Target;
  readonly own: boolean;
}

export interface StageProps {
  readonly content: StageContent;
  readonly size: SlideSize;
  readonly width: number;
  readonly sheet: Sheet;
  readonly selected: Place | null;
  readonly debug: boolean;
  /** The place whose drawn text is hidden beneath the text box. */
  readonly editing: Place | null;
  readonly onSelect: (hit: Hit | null) => void;
  readonly onDragStart: (placed: Placed, event: PointerEvent) => void;
  readonly onOpenText: (target: Target, opening: Opening) => void;
  /** Arrow keys on the selected shape, in EMU of the slide; Shift moves ten times as far. */
  readonly onNudge: (placed: Placed, dx: number, dy: number) => void;
  /** Delete on a shape removes it, and on a cell empties it. */
  readonly onDelete: (target: Target) => void;
  /** Drawn in the slide's own EMU space, over the selection. */
  readonly inSlide?: ReactNode;
  /** Drawn in pixels over the stage. */
  readonly children?: ReactNode;
}

const NUDGE_EMU = 12700;

/** What the slide says of itself, and of what its keys do, to someone who cannot see it. */
function labelOf(chosen: Target | null): string {
  if (chosen === null) return 'Slide: click a shape to select it, double-click to type in it';
  const { placed, cell } = chosen;
  const does =
    cell !== null
      ? 'arrow keys and Tab go to another cell, Enter edits its text, Delete empties it, Escape selects the table'
      : `drag or arrow keys move it, Enter ${placed.table === null ? 'edits its text' : 'goes to its cells'}, Delete removes it`;
  return `Slide, ${nameOf(chosen)} selected: ${does}, Alt+F10 goes to its toolbar`;
}

/** True when a slide-EMU point lies inside a frame, rotation included. */
function inside(frame: Frame, x: number, y: number): boolean {
  const cx = frame.x + frame.cx / 2;
  const cy = frame.y + frame.cy / 2;
  const angle = (-frame.rot * Math.PI) / 180;
  const dx = x - cx;
  const dy = y - cy;
  const lx = dx * Math.cos(angle) - dy * Math.sin(angle);
  const ly = dx * Math.sin(angle) + dy * Math.cos(angle);
  return Math.abs(lx) <= frame.cx / 2 && Math.abs(ly) <= frame.cy / 2;
}

/** An outline and nothing at its corners: a handle would promise the resize that is phase 5's. */
function Outline({ frame, unit, faint }: { frame: Frame; unit: number; faint: boolean }) {
  return (
    <rect
      transform={`rotate(${String(frame.rot)} ${String(frame.x + frame.cx / 2)} ${String(frame.y + frame.cy / 2)})`}
      x={frame.x}
      y={frame.y}
      width={frame.cx}
      height={frame.cy}
      fill="none"
      stroke="var(--accent)"
      strokeWidth={(faint ? 1 : 1.5) * unit}
      strokeOpacity={faint ? 0.5 : 1}
    />
  );
}

/**
 * The selected shape's outline, or its cell's within a fainter one; faint while its text is open.
 */
function Selection({
  target: { placed, cell },
  unit,
  typing,
}: {
  target: Target;
  unit: number;
  typing: boolean;
}) {
  return (
    <>
      <Outline frame={placed.frame} unit={unit} faint={typing || cell !== null} />
      {cell === null ? null : (
        <Outline frame={cellFrame(placed, cell)} unit={unit} faint={typing} />
      )}
    </>
  );
}

/**
 * The frames render-svg does not draw - charts, diagrams, ink - as labelled boxes the slide's own
 * can be selected, moved and deleted from.
 */
function Frames({
  placed,
  sheet,
  unit,
}: {
  placed: readonly Placed[];
  sheet: Sheet;
  unit: number;
}) {
  const frames = placed.filter(
    (one) =>
      one.sheet === sheet &&
      one.table === null &&
      (one.shape.kind === 'graphicFrame' || one.shape.kind === 'contentPart'),
  );
  return (
    <>
      {frames.map((one) => {
        const { frame } = one;
        const kind = one.shape.kind === 'contentPart' ? 'ink' : graphicKind(one.shape.node);
        const label = `${one.shape.name === '' ? kind : one.shape.name} · ${kind}, preserved and not drawn yet`;
        return (
          <g
            key={one.shape.cNvPrId}
            data-shape={one.shape.cNvPrId}
            data-name={one.shape.name}
            transform={`rotate(${String(frame.rot)} ${String(frame.x + frame.cx / 2)} ${String(frame.y + frame.cy / 2)})`}
            style={{ pointerEvents: 'auto', cursor: 'move' }}
          >
            <rect
              x={frame.x}
              y={frame.y}
              width={frame.cx}
              height={frame.cy}
              fill="var(--sunken)"
              fillOpacity={0.6}
              stroke="var(--line-strong)"
              strokeWidth={unit}
              strokeDasharray={`${String(6 * unit)} ${String(4 * unit)}`}
            />
            <text
              x={frame.x + frame.cx / 2}
              y={frame.y + frame.cy / 2}
              textAnchor="middle"
              dominantBaseline="middle"
              fontSize={13 * unit}
              fontFamily="var(--font-sans)"
              fill="var(--fg-muted)"
            >
              {label}
            </text>
          </g>
        );
      })}
    </>
  );
}

/**
 * One slide on screen, with the slide's own shapes selectable.
 *
 * Zoom is a CSS width on a fixed EMU viewBox and never a re-layout - font
 * metrics are not linear in point size, so laying out again at a new zoom would
 * move the line breaks.
 */
export function Stage({
  content,
  size,
  width,
  sheet,
  selected,
  debug,
  editing,
  onSelect,
  onDragStart,
  onOpenText,
  onNudge,
  onDelete,
  inSlide,
  children,
}: StageProps) {
  const { svg, placed, error } = content;
  const surface = useRef<HTMLDivElement>(null);
  /** Whether each of the last two presses was on the slide, and not on a control over it. */
  const presses = useRef<readonly [boolean, boolean]>([false, false]);
  const height = Math.round((width * size.cy) / size.cx);
  const unit = size.cx / width;
  const chosen = selected === null ? null : targetAt(placed, sheet, selected);

  const overlay = useMemo(() => {
    const target = !debug || selected === null ? null : targetAt(placed, sheet, selected);
    if (target === null) return null;
    try {
      return serializeSvg(shapeOverlay(target.placed, { unit }).node);
    } catch {
      // A shape whose geometry will not resolve has no overlay, which is no reason
      // to stop drawing the slide.
      return null;
    }
  }, [debug, placed, sheet, selected, unit]);

  // The drawn text under an open text box would show through it twice.
  useEffect(() => {
    const element = surface.current;
    if (element === null || editing === null) return;
    const group = drawnText(element, editing);
    if (group === null) return;
    group.style.visibility = 'hidden';
    return () => {
      group.style.visibility = '';
    };
  }, [editing, svg]);

  if (error !== null) {
    return (
      <div
        style={{ width, height }}
        className="flex items-center justify-center rounded-control border border-bad/40 bg-bad/5 p-4 text-center font-mono text-[12px] text-bad"
      >
        {error}
      </div>
    );
  }

  /** The shape whose drawing is under the pointer. */
  const drawnAt = (event: ReactMouseEvent, x: number, y: number): Placed | undefined => {
    const target = event.target as Element | null;
    // Text is drawn in a group beside the shape's geometry, not inside it, so a
    // click on a word never reaches `[data-shape]`.
    const hit = target?.closest?.('[data-shape], [data-text]');
    const id = hit?.getAttribute('data-shape') ?? hit?.getAttribute('data-text');
    if (id === null || id === undefined) return undefined;
    const candidates = placed.filter((one) => one.shape.cNvPrId === Number(id));
    const own = candidates.find((one) => one.sheet === sheet);
    const [first] = candidates;
    return own === undefined || (candidates.length > 1 && !inside(own.frame, x, y)) ? first : own;
  };

  const pick = (event: ReactMouseEvent<HTMLDivElement>): Hit | null => {
    const box = event.currentTarget.getBoundingClientRect();
    const x = (event.clientX - box.left) * unit;
    const y = (event.clientY - box.top) * unit;
    const drawn = drawnAt(event, x, y);
    // Nothing is painted where a cell has no fill, so a table is found by where it is.
    const table = placed.findLast((one) => one.sheet === sheet && cellUnder(one, x, y) !== null);
    const above =
      table !== undefined && (drawn === undefined || placed.indexOf(table) > placed.indexOf(drawn));
    const found = above ? table : drawn;
    if (found === undefined) return null;
    const own = found.sheet === sheet;
    return { target: { placed: found, cell: own ? cellUnder(found, x, y) : null }, own };
  };

  const keys = (event: KeyboardEvent<HTMLDivElement>) => {
    // A key in an open text or on a control over the slide is not the slide's.
    if (editing !== null || event.target !== event.currentTarget) return;
    if (event.key === 'Escape') {
      // Out of a cell is its table, and out of that is the slide.
      onSelect(
        chosen === null || chosen.cell === null
          ? null
          : { target: { placed: chosen.placed, cell: null }, own: true },
      );
      return;
    }
    if (chosen === null) return;
    if (event.key === 'F10' && event.altKey) {
      event.preventDefault();
      event.currentTarget
        .querySelector<HTMLElement>('[role="toolbar"] button:not(:disabled)')
        ?.focus();
      return;
    }
    if (event.key === 'Delete' || event.key === 'Backspace') {
      event.preventDefault();
      onDelete(chosen);
      return;
    }
    if (event.key === 'Enter' || event.key === 'F2') {
      event.preventDefault();
      // A table's text is its cells'.
      const cell = chosen.cell === null ? cellAfter(chosen, 1) : null;
      if (cell === null) onOpenText(chosen, 'end');
      else onSelect({ target: { placed: chosen.placed, cell }, own: true });
      return;
    }
    if (chosen.cell !== null) {
      cellKeys(event, chosen);
      return;
    }
    const found = ARROWS[event.key];
    if (found === undefined) return;
    event.preventDefault();
    const step = NUDGE_EMU * (event.shiftKey ? 10 : 1);
    onNudge(chosen.placed, found[0] * step, found[1] * step);
  };

  /** On a cell the arrows and Tab go to another one, and a character is typed over its text. */
  const cellKeys = (event: KeyboardEvent<HTMLDivElement>, target: Target): void => {
    const typed = characterOf(event.nativeEvent, navigator.platform);
    if (typed !== null) {
      event.preventDefault();
      onOpenText(target, { typed });
      return;
    }
    if (event.ctrlKey || event.metaKey || event.altKey) return;
    const arrow = ARROWS[event.key];
    const next =
      event.key === 'Tab'
        ? cellAfter(target, event.shiftKey ? -1 : 1)
        : arrow === undefined
          ? null
          : cellBeside(target, arrow[0], arrow[1]);
    if (arrow !== undefined || next !== null) event.preventDefault();
    if (next !== null) onSelect({ target: { placed: target.placed, cell: next }, own: true });
  };

  return (
    <div
      ref={surface}
      role="application"
      aria-label={labelOf(chosen)}
      tabIndex={0}
      className="stage-surface relative shrink-0 overflow-hidden outline-none focus-visible:ring-2 focus-visible:ring-accent"
      style={{ width, height, touchAction: 'none' }}
      onKeyDown={keys}
      onPointerDownCapture={({ target }) => {
        const onControl = target instanceof Element && target.closest('[role="toolbar"]') !== null;
        presses.current = [presses.current[1], !onControl];
      }}
      onPointerDown={(event) => {
        if (!event.isPrimary) return;
        const hit = pick(event);
        onSelect(hit);
        if (hit?.own === true && event.button === 0)
          onDragStart(hit.target.placed, event.nativeEvent);
      }}
      onDoubleClick={(event) => {
        // The first press may have been on a swatch, which is gone by the second.
        if (presses.current.includes(false)) return;
        const hit = pick(event);
        if (hit?.own === true) onOpenText(hit.target, 'end');
      }}
    >
      <div
        className="absolute inset-0 [&>svg]:h-full [&>svg]:w-full"
        dangerouslySetInnerHTML={{ __html: svg }}
      />
      <svg
        viewBox={`0 0 ${String(size.cx)} ${String(size.cy)}`}
        className="pointer-events-none absolute inset-0 h-full w-full"
        aria-hidden={editing === null}
      >
        <Frames placed={placed} sheet={sheet} unit={unit} />
        {overlay === null ? null : <g dangerouslySetInnerHTML={{ __html: overlay }} />}
        {chosen === null ? null : (
          <Selection target={chosen} unit={unit} typing={editing !== null} />
        )}
        {inSlide}
      </svg>
      {children}
    </div>
  );
}
