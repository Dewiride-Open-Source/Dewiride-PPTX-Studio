/** A deck being edited, apart from the page: what is done to it, taken back, and done again. */

import { parseSheet, tableGrid, type Document, type Shape, type Sheet } from '@pptx-studio/model';
import type { PartStore } from '@pptx-studio/opc';
import type { Frame, Vec } from '@pptx-studio/render-svg';
import {
  applyEdits,
  parseXml,
  serializeXml,
  type XDocument,
  type XElement,
  type XmlEdit,
} from '@pptx-studio/xml';

import type { ReplacedPart } from '@/deck/worker/protocol';
import { planInCell } from './edits/cell.ts';
import { planRecolour, planRecolourText } from './edits/paint.ts';
import { applyAll, type Plan } from './edits/plan.ts';
import { planDelete, planMove } from './edits/shape.ts';
import { paragraphsOf, plainText, planRetext, type Paragraphs } from './edits/text.ts';
import { cellName, shapeName, type Place } from './target.ts';

/** What came of an operation: what was done, or why it was not. */
export interface Outcome {
  readonly said: string | null;
  readonly refused: string | null;
}

const done = (said: string): Outcome => ({ said, refused: null });
const refused = (why: string): Outcome => ({ said: null, refused: why });

/** What takes a change back, or makes it again; of typing also the text before it and after. */
interface Change {
  readonly edits: readonly XmlEdit[];
  readonly from: string | null;
  readonly to: string | null;
}

interface Step {
  readonly label: string;
  readonly partName: string;
  readonly edits: readonly XmlEdit[];
}

/** A drag or a stretch of typing: one step, whose changes stay apart until it ends. */
interface Gesture {
  readonly label: string;
  partName: string | null;
  /** What was made and stands, and what was taken back since; the last of each is at its end. */
  readonly made: Change[];
  readonly undone: Change[];
}

const shapesIn = (shapes: readonly Shape[]): readonly Shape[] =>
  shapes.flatMap((one) => [one, ...shapesIn(one.children)]);

/** A sheet no two of whose shapes have one id: of two alike the later takes one that is free. */
export function withOwnIds(sheet: Sheet): Sheet {
  const ids = shapesIn(sheet.shapes).map(({ cNvPrId }) => cNvPrId);
  const taken = new Set<number>();
  if (new Set(ids).size === ids.length) return sheet;
  let free = ids.reduce((highest, id) => Math.max(highest, id), 0);
  const own = (shape: Shape): Shape => {
    const cNvPrId = taken.has(shape.cNvPrId) ? (free += 1) : shape.cNvPrId;
    taken.add(cNvPrId);
    return { ...shape, cNvPrId, children: shape.children.map(own) };
  };
  return { ...sheet, shapes: sheet.shapes.map(own) };
}

/**
 * An editing session over one deck. The store is the document and the parsed trees are what is
 * edited: after every change the part is written back into the store, and that slide alone read again.
 */
export class Session {
  #document: Document;
  readonly #store: PartStore;
  readonly #trees = new Map<string, XDocument>();
  readonly #rewritten = new Set<string>();
  readonly #past: Step[] = [];
  readonly #future: Step[] = [];
  #open: Gesture | null = null;

  /** `document` is the deck as the store holds it, its slides `withOwnIds`. */
  constructor(store: PartStore, document: Document) {
    this.#store = store;
    this.#document = document;
  }

  get document(): Document {
    return this.#document;
  }

  get canUndo(): boolean {
    return this.#past.length > 0;
  }

  get canRedo(): boolean {
    return this.#future.length > 0;
  }

  /* ---------------------------------------------------------------- changes */

  /** Move a shape by a step in its own coordinates; within a gesture, from where that began. */
  move(partName: string, id: number, frame: Frame, { x, y }: Vec): Outcome | null {
    this.#rewind();
    const plan = (shape: XElement): Plan => planMove(shape, frame, x, y);
    return this.#change(partName, { id, cell: null }, (name) => `Moved ${name}`, plan);
  }

  recolour(partName: string, place: Place, hex: string): Outcome | null {
    const label = (name: string): string => `Filled ${name} ${hex.toUpperCase()}`;
    return this.#change(partName, place, label, (holder) => planRecolour(holder, hex));
  }

  recolourText(partName: string, place: Place, hex: string): Outcome | null {
    const label = (name: string): string => `Coloured the text of ${name} ${hex.toUpperCase()}`;
    return this.#change(partName, place, label, (holder) => planRecolourText(holder, hex));
  }

  /** Give a place another text, `after` being what of it follows the caret where that is known. */
  retext(partName: string, place: Place, text: Paragraphs, after?: Paragraphs): Outcome | null {
    const [from, to] = [this.#textAt(partName, place), plainText(text)];
    if (from === to) return null;
    const plan = (holder: XElement): Plan => planRetext(holder, text, after);
    return this.#change(partName, place, (name) => `Retyped ${name}`, plan, { from, to });
  }

  remove(partName: string, id: number): Outcome | null {
    return this.#change(partName, { id, cell: null }, (name) => `Deleted ${name}`, planDelete);
  }

  #change(
    partName: string,
    { id, cell }: Place,
    label: (name: string) => string,
    plan: (holder: XElement) => Plan,
    typed: Pick<Change, 'from' | 'to'> = { from: null, to: null },
  ): Outcome | null {
    const shape = this.#shapeAt(partName, id);
    if (shape === undefined) return refused(`No shape #${String(id)} on ${partName}.`);
    const name = shapeName(shape);
    let edits: readonly XmlEdit[];
    try {
      edits = applyAll(cell === null ? plan(shape.node) : planInCell(shape, cell, plan));
    } catch (cause) {
      return refused(cause instanceof Error ? cause.message : String(cause));
    }
    if (edits.length === 0) return null;
    const open = this.#open;
    const said = open?.label ?? label(cell === null ? name : cellName(cell, name));
    if (open === null) {
      this.#past.push({ label: said, partName, edits });
      this.#future.length = 0;
    } else {
      open.partName = partName;
      open.made.push({ edits, ...typed });
      open.undone.length = 0;
    }
    this.#commit(partName);
    return done(said);
  }

  /* --------------------------------------------------------------- gestures */

  /** Begin a step that takes in every change until it ends, once whatever was open has. */
  begin(label: string): Outcome | null {
    const ended = this.end();
    this.#open = { label, partName: null, made: [], undone: [] };
    return ended;
  }

  end(): Outcome | null {
    const open = this.#open;
    this.#open = null;
    if (open === null || open.partName === null || open.made.length === 0) return null;
    const edits = open.made.toReversed().flatMap((change) => change.edits);
    this.#past.push({ label: open.label, partName: open.partName, edits });
    this.#future.length = 0;
    return done(open.label);
  }

  /** Whether the open step has a change to take back, or one taken back to make again. */
  holds(way: 'undo' | 'redo'): boolean {
    const changes = way === 'undo' ? this.#open?.made : this.#open?.undone;
    return changes !== undefined && changes.length > 0;
  }

  /** Take back all of the open step, and close it. */
  cancel(): Outcome | null {
    const open = this.#open;
    const isMade = open !== null && open.made.length > 0;
    this.#rewind();
    this.#open = null;
    if (!isMade || open.partName === null) return null;
    this.#commit(open.partName);
    return done(`Cancelled ${open.label}`);
  }

  /**
   * Take typing back to where the text was last this one, or on again to where it next was. Nothing
   * where the open step never held it, as when what the browser took back was not typed here.
   */
  retrace(way: 'back' | 'on', text: Paragraphs): Outcome | null {
    const open = this.#open;
    if (open === null || open.partName === null) return null;
    const wanted = plainText(text);
    const [from, onto, end] =
      way === 'back'
        ? ([open.made, open.undone, 'from'] as const)
        : ([open.undone, open.made, 'to'] as const);
    const at = from.findLastIndex((change) => change[end] === wanted);
    if (at < 0) return null;
    while (from.length > at) this.#cross(from, onto);
    this.#commit(open.partName);
    return done(open.label);
  }

  /** Take the open step back to where it began. */
  #rewind(): void {
    const open = this.#open;
    if (open === null) return;
    while (open.made.length > 0) this.#cross(open.made, open.undone);
  }

  #cross(from: Change[], onto: Change[]): void {
    const change = from.pop();
    if (change !== undefined) onto.push({ ...change, edits: applyEdits(change.edits) });
  }

  /* ------------------------------------------------------------- undo, redo */

  undo(): Outcome | null {
    return this.#step(this.#past, this.#future, 'Undid');
  }

  redo(): Outcome | null {
    return this.#step(this.#future, this.#past, 'Redid');
  }

  #step(from: Step[], onto: Step[], what: string): Outcome | null {
    this.end();
    const step = from.pop();
    if (step === undefined) return null;
    onto.push({ ...step, edits: applyEdits(step.edits) });
    this.#commit(step.partName);
    return done(`${what}: ${step.label}`);
  }

  /* ----------------------------------------------------------------- parts */

  /** Every part written to so far, as the Worker's validate and export take them. */
  replaced(): readonly ReplacedPart[] {
    return [...this.#rewritten].map((part) => ({
      part,
      bytes: this.#store.read(part).slice().buffer,
    }));
  }

  /** A shape of a slide as read from the tree that is edited. */
  #shapeAt(partName: string, id: number): Shape | undefined {
    if (!this.#trees.has(partName)) {
      this.#trees.set(partName, parseXml(this.#store.read(partName)));
      this.#read(partName);
    }
    const sheet = this.#document.slides.find((one) => one.partName === partName);
    return shapesIn(sheet?.shapes ?? []).find(({ cNvPrId }) => cNvPrId === id);
  }

  #textAt(partName: string, { id, cell }: Place): string {
    const shape = this.#shapeAt(partName, id);
    const text =
      cell === null || shape?.table === undefined
        ? shape?.text
        : tableGrid(shape.table).positions[cell.row]?.[cell.col]?.cell?.text;
    return plainText(paragraphsOf(text));
  }

  #commit(partName: string): void {
    const tree = this.#trees.get(partName);
    if (tree === undefined) return;
    this.#store.replacePart(partName, serializeXml(tree));
    this.#rewritten.add(partName);
    this.#read(partName);
  }

  #read(partName: string): void {
    const tree = this.#trees.get(partName);
    const index = this.#document.slides.findIndex((one) => one.partName === partName);
    const was = this.#document.slides[index];
    if (tree === undefined || was === undefined) return;
    const sheet = withOwnIds({ ...was, ...parseSheet(tree.root, partName) });
    this.#document = { ...this.#document, slides: this.#document.slides.with(index, sheet) };
  }
}
