'use client';

import { Download, Redo2, Undo2 } from 'lucide-react';
import { useEffect, useMemo, useRef, useState, type KeyboardEvent } from 'react';

import { textBlocksOf, type Placed } from '@pptx-studio/render-svg';

import { useDocument } from '@/deck/document';
import { DeckWorkerError, useDeckWorker } from '@/deck/worker/client';
import { Button } from '@/design/button';
import { Callout } from '@/design/callout';
import { Code, Kbd } from '@/design/code';
import { Slider, Switch } from '@/design/field';
import { Panel } from '@/design/panel';
import { ErrorState, Status, type Failure } from '@/design/state';
import type { DemoProps } from '../registry';
import { paragraphsOf, type Paragraphs } from './edits/text.ts';
import { historyOf } from './keys.ts';
import { Stage, useStage, type Hit } from './stage';
import { SvgSource } from './svg-source';
import {
  cellAfter,
  fillOf,
  fillRefused,
  nameOf,
  placeOf,
  resolvedLook,
  samePlace,
  settingOf,
  shapeName,
  stepWithin,
  targetAt,
  textColourOf,
  textOf,
  textRefused,
  type Place,
  type Target,
  type TextLook,
  type TextSetting,
} from './target.ts';
import { drawnLook, TextBox, type Opening } from './text-box';
import { Toolbar } from './toolbar';
import { useEditor } from './use-editor';

const MIME = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';

const HOW = `import { PartStore } from '@pptx-studio/opc';
import { loadDocument, parseSheet } from '@pptx-studio/model';
import { slideNode, serializeSvg, flatten, mediaFromStore, createTextEngine } from '@pptx-studio/render-svg';
import { parseXml, serializeXml, applyEdits, insertInOrder, newElement, newAttribute } from '@pptx-studio/xml';

const store = PartStore.open(bytes);
const doc = loadDocument(store);
const text = createTextEngine({ defaultTextStyle: doc.defaultTextStyle });

// Draw a slide, and get every shape's frame back for hit-testing.
const { node, placed } = slideNode(doc.slides[0], doc.slideSize, { media: mediaFromStore(store), text });
const svg = serializeSvg(node);
const shapes = flatten(placed);

// Edit the slide's own XML. insertInOrder puts a new element where the schema does;
// applyEdits returns the inverses, which is undo.
const tree = parseXml(store.read(doc.slides[0].partName));
const spPr = /* the selected shape's p:spPr */ null;
const inverses = applyEdits([
  insertInOrder(spPr, newElement('a:solidFill', [], [newElement('a:srgbClr', [newAttribute('val', 'E8453C')])])),
]);

// Write the part back and re-read that one sheet; every other part is untouched bytes.
store.replacePart(doc.slides[0].partName, serializeXml(tree));
const sheet = { ...doc.slides[0], ...parseSheet(tree.root, doc.slides[0].partName) };`;

interface Editing {
  readonly place: Place;
  readonly look: TextLook;
  readonly setting: TextSetting;
  readonly initial: Paragraphs;
  readonly opening: Opening;
}

/** Something said that is not an edit, until the next edit. */
interface Note {
  readonly text: string;
  readonly version: number;
}

const KEYS = new WeakMap<Uint8Array, number>();
let next = 0;

/** A key per deck, so a new deck mounts a fresh editor with nothing carried over. */
function keyOf(bytes: Uint8Array | null): number {
  if (bytes === null) return -1;
  let key = KEYS.get(bytes);
  if (key === undefined) {
    key = next;
    next += 1;
    KEYS.set(bytes, key);
  }
  return key;
}

export default function EditorDemo({ full }: DemoProps) {
  const { bytes } = useDocument();
  return <Editor key={keyOf(bytes)} full={full} />;
}

function Editor({ full }: DemoProps) {
  const { parsed, failure, loading, bytes, name } = useDocument();
  const editor = useEditor(bytes, parsed?.document ?? null);
  const worker = useDeckWorker();
  const wrapper = useRef<HTMLDivElement>(null);
  const [at, setAt] = useState(0);
  const [selected, setSelected] = useState<Place | null>(null);
  const [editing, setEditing] = useState<Editing | null>(null);
  const [debug, setDebug] = useState(false);
  const [zoom, setZoom] = useState<number | null>(null);
  const [fit, setFit] = useState(820);
  const frame = useRef<HTMLDivElement>(null);
  const [note, setNote] = useState<Note | null>(null);
  const [exporting, setExporting] = useState(false);
  const [exportFailure, setExportFailure] = useState<Failure | null>(null);
  const textOpen = useRef(false);
  const picking = useRef(false);

  const { document, version } = editor;
  const sheet = document?.slides[Math.min(at, (document?.slides.length ?? 1) - 1)];
  const size = document?.slideSize;
  const drawn = useStage(sheet, size, parsed?.text ?? null, `e${String(at)}`, parsed?.media);
  // A download ends some renders after the one it was asked for in.
  const latestVersion = useRef(version);
  useEffect(() => {
    latestVersion.current = version;
  }, [version]);
  const say = (text: string | null): void =>
    setNote(text === null ? null : { text, version: latestVersion.current });

  // The slide fills the width it has until the zoom slider says otherwise.
  useEffect(() => {
    const element = frame.current;
    if (element === null) return;
    const observer = new ResizeObserver((entries) => {
      const width = entries[0]?.contentRect.width;
      if (width !== undefined && width > 0) setFit(Math.max(320, Math.floor(width)));
    });
    observer.observe(element);
    return () => observer.disconnect();
  }, []);

  const chosen = useMemo(
    () =>
      selected === null || sheet === undefined ? null : targetAt(drawn.placed, sheet, selected),
    [drawn.placed, selected, sheet],
  );

  if (loading) return <Status busy>Reading the deck…</Status>;
  if (failure !== null) return <ErrorState {...failure} />;
  if (parsed === null || document === null || sheet === undefined || size === undefined) {
    return <p className="text-[13px] text-fg-muted">This package has no slides.</p>;
  }

  const { partName } = sheet;
  const width = zoom ?? fit;
  const unit = size.cx / width;
  const stageHeight = Math.round((width * size.cy) / size.cx);

  // The keys are the slide's; a control that unmounts under the focus hands it back.
  const focusStage = (): void =>
    wrapper.current?.querySelector<HTMLElement>('.stage-surface')?.focus();

  const closeText = (commit: boolean): void => {
    if (!textOpen.current) return;
    textOpen.current = false;
    if (commit) editor.end();
    else editor.cancel();
    setEditing(null);
    focusStage();
  };

  const openText = (target: Target, opening: Opening): void => {
    if (textOpen.current) return;
    const refused = textRefused(target);
    if (refused !== null) {
      say(`${nameOf(target)}: ${refused}.`);
      return;
    }
    const place = placeOf(target);
    const surface = wrapper.current?.querySelector('.stage-surface') ?? null;
    const look =
      (surface === null ? null : drawnLook(surface, place)) ?? resolvedLook(target, parsed.text);
    textOpen.current = true;
    editor.begin(`Retyped ${nameOf(target)}`);
    say(null);
    setSelected(place);
    const setting = settingOf(target, parsed.text);
    setEditing({ place, look, setting, initial: paragraphsOf(textOf(target)), opening });
  };

  /** Tab in a cell: its text is done, and the next cell's is all selected. */
  const tabFrom = (target: Target, step: 1 | -1): void => {
    closeText(true);
    const next = cellAfter(target, step);
    if (next !== null) openText({ placed: target.placed, cell: next }, 'all');
  };

  const pickEnd = (): void => {
    if (!picking.current) return;
    picking.current = false;
    editor.end();
  };

  const select = (hit: Hit | null): void => {
    closeText(true);
    say(
      hit !== null && !hit.own
        ? `${nameOf(hit.target)} comes from the ${hit.target.placed.sheet.kind}; editing it there is phase 7.`
        : null,
    );
    setSelected(hit?.own === true ? placeOf(hit.target) : null);
  };

  /**
   * A shape follows the pointer that took it until its button is up. Until then every key is the
   * drag's: Escape puts the shape back, and the others wait for a slide that stands still.
   */
  const dragStart = (placed: Placed, from: PointerEvent): void => {
    const { frame, shape } = placed;
    const listening = new AbortController();
    let began = false;
    const finish = (keep: boolean): void => {
      listening.abort();
      if (!began) return;
      if (keep) editor.end();
      else editor.cancel();
    };
    const move = (to: PointerEvent): void => {
      if (to.pointerId !== from.pointerId) return;
      // Its button came up where the page did not hear of it.
      if (to.buttons === 0) {
        finish(true);
        return;
      }
      const [x, y] = [to.clientX - from.clientX, to.clientY - from.clientY];
      // Under three pixels it is a click, which is no edit.
      if (!began && Math.abs(x) + Math.abs(y) < 3) return;
      if (!began) editor.begin(`Moved ${shapeName(shape)}`);
      began = true;
      const step = stepWithin(drawn.placed, placed, x * unit, y * unit);
      editor.move(partName, shape.cNvPrId, frame, step);
    };
    const keys = (event: globalThis.KeyboardEvent): void => {
      event.preventDefault();
      event.stopPropagation();
      if (event.key === 'Escape') finish(false);
    };
    const { signal } = listening;
    const ends = (keep: boolean) => (event: PointerEvent) => {
      if (event.pointerId === from.pointerId) finish(keep);
    };
    window.addEventListener('pointermove', move, { signal });
    window.addEventListener('pointerup', ends(true), { signal });
    window.addEventListener('pointercancel', ends(false), { signal });
    window.addEventListener('keydown', keys, { signal, capture: true });
  };

  const colours = {
    fill: { apply: editor.recolour, label: (name: string) => `Filled ${name}` },
    text: { apply: editor.recolourText, label: (name: string) => `Coloured the text of ${name}` },
  } as const;

  // The browser's own picker gives a colour per movement, which are one step together.
  const pick = (which: 'fill' | 'text', hex: string, live: boolean): void => {
    if (chosen === null) return;
    if (!live) pickEnd();
    if (live && !picking.current) {
      picking.current = true;
      editor.begin(colours[which].label(nameOf(chosen)));
    }
    colours[which].apply(partName, placeOf(chosen), hex);
  };

  const remove = ({ shape }: Placed): void => {
    closeText(true);
    pickEnd();
    if (editor.remove(partName, shape.cNvPrId)) setSelected(null);
    focusStage();
  };

  /**
   * The Delete key: a cell is emptied, for it cannot be taken out of its table, and a shape goes.
   */
  const clear = (target: Target): void => {
    if (target.cell === null) {
      remove(target.placed);
      return;
    }
    editor.begin(`Emptied ${nameOf(target)}`);
    editor.retext(partName, placeOf(target), [['']]);
    editor.end();
  };

  const keys = (event: KeyboardEvent<HTMLDivElement>): void => {
    const way = editing === null ? historyOf(event.nativeEvent) : null;
    if (way === null) return;
    event.preventDefault();
    editor[way]();
  };

  /** Undo or redo in an open text that has none of its own left: it closes, and the deck's is done. */
  const historyFromText = (way: 'undo' | 'redo'): boolean => {
    if (editor.holds(way)) return false;
    closeText(true);
    editor[way]();
    return true;
  };

  const download = (): void => {
    const current = worker.current;
    if (current === null || bytes === null) return;
    closeText(true);
    setExporting(true);
    setExportFailure(null);
    const file = name ?? 'deck.pptx';
    current
      .export(bytes, editor.replaced())
      .then((done) => {
        const url = URL.createObjectURL(new Blob([done.bytes], { type: MIME }));
        const anchor = window.document.createElement('a');
        anchor.href = url;
        anchor.download = file;
        anchor.click();
        URL.revokeObjectURL(url);
        say(
          `Downloaded ${file}: ${String(done.rewritten.length)} part${done.rewritten.length === 1 ? '' : 's'} rewritten, ${String(done.streamed)} streamed out untouched.`,
        );
      })
      .catch((cause: unknown) =>
        setExportFailure(
          cause instanceof DeckWorkerError ? cause.failure : { message: String(cause) },
        ),
      )
      .finally(() => setExporting(false));
  };

  const typing =
    editing === null || chosen === null
      ? undefined
      : textBlocksOf(chosen.placed, parsed.text).find(({ cell }) =>
          samePlace(placeOf({ placed: chosen.placed, cell }), editing.place),
        );
  const noted = note?.version === version ? note.text : null;
  const refused = noted === null ? editor.refused : null;
  const status =
    noted ??
    refused ??
    editor.said ??
    'Click a shape or a cell of a table to select it. Double-click to type in it, pick its fill or text colour from the toolbar, or drag it.';

  return (
    <div ref={wrapper} className="flex flex-col gap-3" onKeyDown={keys}>
      <div className="flex flex-wrap items-center gap-2">
        <div className="flex gap-1 overflow-x-auto pb-1" role="tablist" aria-label="Slides">
          {document.slides.map((one, index) => (
            <button
              key={one.partName}
              type="button"
              role="tab"
              aria-selected={index === at}
              onClick={() => {
                closeText(true);
                setAt(index);
                setSelected(null);
                say(null);
              }}
              className={`shrink-0 rounded-control border px-2 py-1 font-mono text-[12px] ${
                index === at
                  ? 'border-accent bg-accent-soft text-fg'
                  : 'border-line text-fg-muted hover:border-line-strong'
              }`}
            >
              {index + 1}
            </button>
          ))}
        </div>
        <div className="ml-auto flex flex-wrap items-center gap-2">
          <Button
            size="sm"
            variant="ghost"
            disabled={!editor.canUndo}
            onClick={editor.undo}
            title="Undo (Ctrl+Z)"
          >
            <Undo2 size={14} aria-hidden /> Undo
          </Button>
          <Button
            size="sm"
            variant="ghost"
            disabled={!editor.canRedo}
            onClick={editor.redo}
            title="Redo (Ctrl+Y)"
          >
            <Redo2 size={14} aria-hidden /> Redo
          </Button>
          <Button size="sm" variant="primary" disabled={exporting} onClick={download}>
            <Download size={14} aria-hidden /> {exporting ? 'Exporting…' : 'Download .pptx'}
          </Button>
        </div>
      </div>

      <div
        ref={frame}
        className="max-w-full overflow-auto rounded-frame border border-line bg-desk p-3"
      >
        <Stage
          content={drawn}
          size={size}
          width={width}
          sheet={sheet}
          selected={selected}
          debug={debug}
          editing={editing?.place ?? null}
          onSelect={select}
          onDragStart={dragStart}
          onOpenText={openText}
          onNudge={(placed, dx, dy) =>
            editor.move(
              partName,
              placed.shape.cNvPrId,
              placed.frame,
              stepWithin(drawn.placed, placed, dx, dy),
            )
          }
          onDelete={clear}
          inSlide={
            editing === null || chosen === null || typing === undefined ? null : (
              <TextBox
                key={`${String(at)} ${nameOf(chosen)} ${String(editing.place.id)}`}
                name={nameOf(chosen)}
                text={typing}
                setting={editing.setting}
                look={editing.look}
                initial={editing.initial}
                opening={editing.opening}
                onInput={(paragraphs, after, history) => {
                  // What the browser takes back has its looks back too, unless it was not typed here.
                  if (history !== undefined && editor.retrace(history, paragraphs)) return;
                  editor.retext(partName, editing.place, paragraphs, after);
                }}
                onCommit={() => closeText(true)}
                onCancel={() => closeText(false)}
                onHistory={historyFromText}
                onTab={chosen.cell === null ? undefined : (step) => tabFrom(chosen, step)}
              />
            )
          }
        >
          {chosen === null || editing !== null ? null : (
            <Toolbar
              key={`${nameOf(chosen)} ${String(chosen.placed.shape.cNvPrId)}`}
              name={nameOf(chosen)}
              shape={shapeName(chosen.placed.shape)}
              frame={chosen.placed.frame}
              unit={unit}
              stage={{ width, height: stageHeight }}
              fill={{
                value: fillOf(chosen),
                refused: fillRefused(chosen),
                onPick: (hex, live) => pick('fill', hex, live),
                onEnd: pickEnd,
              }}
              text={{
                value: textColourOf(chosen, parsed.text),
                refused: textRefused(chosen),
                onPick: (hex, live) => pick('text', hex, live),
                onEnd: pickEnd,
              }}
              textRefused={textRefused(chosen)}
              onText={() => openText(chosen, 'end')}
              onDelete={() => remove(chosen.placed)}
            />
          )}
        </Stage>
      </div>

      <div className="flex flex-wrap items-center gap-3 text-[12px]">
        <p
          role="status"
          aria-live="polite"
          className={`min-w-0 basis-full sm:flex-1 sm:basis-auto ${refused === null ? 'text-fg-muted' : 'text-warn'}`}
        >
          {status}
        </p>
        <span className="inline-flex items-center gap-2 text-fg-muted">
          zoom
          <Slider
            ariaLabel="Zoom"
            min={360}
            max={1400}
            step={20}
            value={width}
            onChange={setZoom}
            format={(v) => `${String(Math.round((v / 960) * 100))}%`}
          />
        </span>
        <Switch checked={debug} onChange={setDebug}>
          overlay
        </Switch>
      </div>
      {exportFailure === null ? null : <ErrorState {...exportFailure} />}

      {full ? (
        <>
          {drawn.error === null ? (
            <SvgSource
              svg={drawn.svg}
              name={`${(name ?? 'deck').replace(/\.ppt[xm]$/, '')}-slide-${String(at + 1)}`}
            />
          ) : null}
          <Panel title="Keys">
            <dl className="grid grid-cols-[auto_1fr] gap-x-4 gap-y-1.5 p-4 text-[13px] text-fg-muted">
              <dt>
                <Kbd>drag</Kbd>
              </dt>
              <dd>
                move the shape, and <Kbd>Esc</Kbd> puts it back; the arrow keys nudge it a point,
                with <Kbd>Shift</Kbd> ten
              </dd>
              <dt>
                <Kbd>double-click</Kbd> / <Kbd>Enter</Kbd>
              </dt>
              <dd>
                type in the shape or the cell; <Kbd>Enter</Kbd> is a new paragraph, <Kbd>Shift</Kbd>
                +<Kbd>Enter</Kbd> a line break, <Kbd>Esc</Kbd> puts the text back
              </dd>
              <dt>
                <Kbd>Tab</Kbd> / <Kbd>Shift</Kbd>+<Kbd>Tab</Kbd>
              </dt>
              <dd>
                the next cell of a table, or the one before it; with a cell selected the arrow keys
                go to the one beside it, and a letter is typed over its text
              </dd>
              <dt>
                <Kbd>Alt</Kbd>+<Kbd>F10</Kbd>
              </dt>
              <dd>
                the toolbar, whose Fill and Text each open eight swatches and a picker; a colour is
                one undo step, and <Kbd>Esc</Kbd> goes back to the slide
              </dd>
              <dt>
                <Kbd>Delete</Kbd>
              </dt>
              <dd>
                remove the shape, or empty the cell; <Kbd>Esc</Kbd> first goes from a cell to its
                table
              </dd>
              <dt>
                <Kbd>Ctrl</Kbd>+<Kbd>Z</Kbd> / <Kbd>Ctrl</Kbd>+<Kbd>Y</Kbd>
              </dt>
              <dd>undo and redo, each step the exact inverse of the XML edit it undoes</dd>
            </dl>
          </Panel>
          <Panel title="How this page does it">
            <div className="p-4">
              <Code code={HOW} />
            </div>
          </Panel>
          <Callout kind="honest">
            <p>
              Move, fill, colour the text, type and delete - not yet resize, rotate, add a shape,
              pick a font, a size or a bullet, which are phases 5 and 6. What you type takes the
              look of the text it replaces or follows, as in PowerPoint, though the box you type in
              shows one look until it closes. A table's cells take text and colours one at a time;
              its rows and columns cannot yet be added, removed or resized. A dragged placeholder
              gets a position of its own, as PowerPoint writes it; Reset and Change Layout, which
              take it back, are phase 7. Charts and SmartArt can be moved and deleted but are drawn
              as frames until their phases draw them.
            </p>
          </Callout>
        </>
      ) : null}
    </div>
  );
}
