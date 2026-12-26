/**
 * Typing: a text before and after, compared, and what changed written as PowerPoint writes it.
 *
 * A text is a row of characters, each drawn by an `a:rPr`. A line break and a paragraph's mark are
 * characters too, and a mark is drawn by its paragraph's `a:endParaRPr` (C14, ADR 0070).
 */

import {
  childElements,
  insertInOrder,
  isXmlCodePoint,
  newAttribute,
  newElement,
  newText,
  type XElement,
  type XmlEdit,
} from '@pptx-studio/xml';
import type { TextBody } from '@pptx-studio/model';

import { NS_A, child, contentElements, is, paragraphElements, textBody, textIn } from './locate.ts';
import { NotEditable, cloneOf, drawingPrefix, qn, type Plan } from './plan.ts';

/** One entry per paragraph, each split at its line breaks. */
export type Paragraphs = readonly (readonly string[])[];

/** A text as the model reads it; a field gives the text PowerPoint cached for it. */
export function paragraphsOf(text: TextBody | undefined): Paragraphs {
  if (text === undefined) return [['']];
  return text.paragraphs.map((paragraph) => {
    const segments = [''];
    for (const one of paragraph.content) {
      if (one.kind === 'br') segments.push('');
      else segments[segments.length - 1] += one.text;
    }
    return segments;
  });
}

const BREAK = '\v';
const MARK = '\n';

/** A character as it is read, or as many as one run will hold when they are written. */
interface Piece {
  /** Its text, `BREAK` or `MARK`; nothing for markup that holds no text and keeps its place. */
  readonly value: string;
  /** Its `a:rPr`; of a mark its `a:endParaRPr`, or the last `a:rPr` where there is none. */
  readonly look: XElement | undefined;
  /** The run, break, field or other markup it is in; a mark and what is new are in none. */
  readonly holder?: XElement | undefined;
}

const isMark = (one: Piece | undefined): boolean => one?.value === MARK;
const isRun = (one: XElement | undefined): boolean => one !== undefined && is(one, NS_A, 'r');
const isField = (one: XElement | undefined): boolean => one !== undefined && is(one, NS_A, 'fld');

/** Everything in a paragraph but its properties and its mark's. */
const contentsOf = (paragraph: XElement): XElement[] =>
  childElements(paragraph).filter((one) => !is(one, NS_A, 'pPr') && !is(one, NS_A, 'endParaRPr'));

/**
 * How a paragraph's mark looks where nothing is said of it: as its last run, break or field does, or
 * in a blank one as the mark before it (C14, `silent`).
 */
function unsaidLook(paragraph: XElement, before: XElement | undefined): XElement | undefined {
  const last = contentElements(paragraph).at(-1);
  return last === undefined ? before : child(last, NS_A, 'rPr');
}

/** A paragraph's characters and its mark; a run of no text is none of them. */
function charactersOf(paragraph: XElement, before: XElement | undefined): Piece[] {
  const characters = contentsOf(paragraph).flatMap((holder): Piece[] => {
    const look = child(holder, NS_A, 'rPr');
    if (is(holder, NS_A, 'br')) return [{ value: BREAK, look, holder }];
    const text = isRun(holder) || isField(holder) ? textIn(holder) : '';
    const values = [...text.replaceAll('\n', BREAK)];
    if (values.length > 0) return values.map((value) => ({ value, look, holder }));
    return isRun(holder) ? [] : [{ value: '', look, holder }];
  });
  const look = child(paragraph, NS_A, 'endParaRPr') ?? unsaidLook(paragraph, before);
  return [...characters, { value: MARK, look }];
}

/** The characters of one paragraph after another. */
function rowOf(paragraphs: readonly XElement[]): Piece[] {
  let mark: XElement | undefined;
  return paragraphs.flatMap((paragraph) => {
    const pieces = charactersOf(paragraph, mark);
    mark = pieces.at(-1)?.look;
    return pieces;
  });
}

/** The same row for a text that is wanted, without what XML cannot hold. */
function valuesOf(wanted: Paragraphs): string[] {
  const paragraphs = wanted.length === 0 ? [['']] : wanted;
  return paragraphs.flatMap((segments) => {
    const values = [...segments.join(BREAK).replaceAll(/\r\n?|\n/g, BREAK)];
    const held = values.filter((one) => one === BREAK || isXmlCodePoint(one.codePointAt(0) ?? 0));
    return [...held, MARK];
  });
}

/** A text as one string, the same for any two that would be written alike. */
export const plainText = (paragraphs: Paragraphs): string => valuesOf(paragraphs).join('');

/* -------------------------------------------------------------------------- */
/* what changed                                                               */
/* -------------------------------------------------------------------------- */

interface Change {
  /** The first character replaced and the one after the last, or a caret where they are one. */
  readonly from: number;
  readonly to: number;
  readonly typed: readonly string[];
}

/** Where a row's ending begins, when these values are its ending. */
function beginningOf(ending: readonly string[], row: readonly Piece[]): number | undefined {
  let at = row.length - 1;
  for (const value of ending.toReversed()) {
    while (row[at]?.value === '') at -= 1;
    if (row[at]?.value !== value) return undefined;
    at -= 1;
  }
  return at + 1;
}

/**
 * What turns one row into the other: up to the caret if that is known, else begun as late as it can
 * be.
 */
function changeBetween(
  was: readonly Piece[],
  now: readonly string[],
  after: readonly string[] = [],
): Change {
  const caret = after.length === 0 ? undefined : beginningOf(after, was);
  // The last mark is nobody's to type.
  let [to, end] =
    caret === undefined ? [was.length - 1, now.length - 1] : [caret, now.length - after.length];
  let [from, start] = [0, 0];
  for (let at = 0; at < to && start < end; at++) {
    const value = was[at]?.value;
    if (value === '') continue;
    if (value !== now[start]) break;
    start += 1;
    from = at + 1;
  }
  while (to > from) {
    const value = was[to - 1]?.value;
    if (value !== '') {
      if (caret !== undefined || end === start || value !== now[end - 1]) break;
      end -= 1;
    }
    to -= 1;
  }
  // Markup without text is after a caret that follows a character, and before any other change.
  if (to > from || from === 0 || isMark(was[from - 1])) {
    while (was[from]?.value === '') from += 1;
    to = Math.max(from, to);
  }
  return { from, to, typed: now.slice(start, end) };
}

/* -------------------------------------------------------------------------- */
/* how it looks                                                               */
/* -------------------------------------------------------------------------- */

/** What a run notes of its last proofing, which is of the text it had (ECMA-376 §21.1.2.3.9). */
const PROOFED: ReadonlySet<string> = new Set(['dirty', 'err', 'smtClean']);

const linksIn = (look: XElement | undefined): XElement[] =>
  look === undefined
    ? []
    : childElements(look).filter(
        (one) => is(one, NS_A, 'hlinkClick') || is(one, NS_A, 'hlinkMouseOver'),
      );

/** A look for other text than it was written for, less some of what is in it. */
function lookAs(qname: string, look: XElement, less: readonly XElement[] = []): XElement {
  return newElement(
    qname,
    look.attributes
      .filter((attr) => !PROOFED.has(attr.qname))
      .map((attr) => newAttribute(attr.qname, attr.value, attr.quote)),
    childElements(look)
      .filter((one) => !less.includes(one))
      .map((one) => cloneOf(one)),
  );
}

/** A look as text, whichever element it is written in; none at all is an empty one. */
function saying(look: XElement | undefined): string {
  if (look === undefined) return '()';
  const attributes = look.attributes.filter((attr) => !PROOFED.has(attr.qname));
  const said = attributes.map((attr) => `${attr.qname}="${attr.value}"`).sort();
  return `(${said.join(' ')}${childElements(look)
    .map((one) => one.qname + saying(one))
    .join('')})`;
}

const sameLook = (a: XElement | undefined, b: XElement | undefined): boolean =>
  a === b || saying(a) === saying(b);

/**
 * What is typed, as the first character it replaces; at a caret as the one before it in its
 * paragraph, or the one after. A link takes it in unless text outside the link follows.
 */
function typedOver(was: readonly Piece[], { from, to, typed }: Change): Piece[] {
  const holdsText = ({ value }: Piece): boolean => value !== '';
  const before = was.slice(0, from).findLast(holdsText);
  const copied = from === to && before !== undefined && !isMark(before) ? before : was[from];
  const next = was.slice(to).find(holdsText);
  const links = isMark(next) || linksIn(next?.look).length > 0 ? [] : linksIn(copied?.look);
  if (copied?.look !== undefined && links.length > 0) {
    const look = lookAs(copied.look.qname, copied.look, links);
    return typed.map((value) => ({ value, look }));
  }
  const holder = isRun(copied?.holder) ? copied?.holder : undefined;
  return typed.map((value) => {
    const inRun = value !== BREAK && value !== MARK;
    return { value, look: copied?.look, holder: inRun ? holder : undefined };
  });
}

/* -------------------------------------------------------------------------- */
/* paragraphs of runs                                                         */
/* -------------------------------------------------------------------------- */

interface Line {
  readonly pieces: readonly Piece[];
  readonly mark: XElement | undefined;
}

/**
 * Whether a character belongs with the piece before it: in one element, or new text of one look.
 */
const goesOn = (last: Piece, { value, look, holder }: Piece): boolean =>
  holder === undefined
    ? last.holder === undefined && last.look === look && value !== BREAK && last.value !== BREAK
    : last.holder === holder;

/** Characters as the paragraphs and runs that are to hold them, each old element once. */
function linesOf(characters: readonly Piece[]): Line[] {
  const lines: Line[] = [];
  const used = new Set<XElement | undefined>();
  let pieces: Piece[] = [];
  for (const { value, look, holder: was } of characters) {
    if (value === MARK) {
      lines.push({ pieces, mark: look });
      pieces = [];
      continue;
    }
    const last = pieces.at(-1);
    // What a run holds beyond something new is a run of its own.
    const holder = used.has(was) && last?.holder !== was ? undefined : was;
    if (last !== undefined && goesOn(last, { value, look, holder })) {
      pieces[pieces.length - 1] = { ...last, value: last.value + value };
    } else {
      pieces.push({ value, look, holder });
    }
    used.add(holder);
  }
  return lines;
}

/**
 * The paragraphs a change leaves of those it reaches. A field cut in two is text like any other.
 */
function changedLines(was: readonly Piece[], change: Change): Line[] {
  const { from, to } = change;
  const cut = [from, to]
    .map((at) => (was[at - 1]?.holder === was[at]?.holder ? was[at]?.holder : undefined))
    .filter(isField);
  const kept = was.slice(from, to).filter(({ value, holder }) => value === '' && !isField(holder));
  return linesOf(
    [
      ...was.slice(was.slice(0, from).findLastIndex(isMark) + 1, from),
      ...typedOver(was, change),
      ...kept,
      ...was.slice(to, to + was.slice(to).findIndex(isMark) + 1),
    ].map((one) => (cut.includes(one.holder) ? { value: one.value, look: one.look } : one)),
  );
}

/* -------------------------------------------------------------------------- */
/* writing them                                                               */
/* -------------------------------------------------------------------------- */

const written = (value: string): string => value.replaceAll(BREAK, '\n');

/** A run or a line break that was not there. */
function newPiece(a: string, { value, look }: Piece): XElement {
  const props = look === undefined ? [] : [lookAs(qn(a, 'rPr'), look)];
  if (value === BREAK) return newElement(qn(a, 'br'), [], props);
  const t = newElement(qn(a, 't'), [], [newText(written(value))]);
  return newElement(qn(a, 'r'), [], [...props, t]);
}

/** Other text for a run that stays, and none of what was noted of its proofing. */
function retyped({ holder: run, value }: Piece): XmlEdit[] {
  const t = run === undefined || !isRun(run) ? undefined : child(run, NS_A, 't');
  if (run === undefined || t === undefined || textIn(run) === written(value)) return [];
  const rPr = child(run, NS_A, 'rPr');
  const noted = rPr?.attributes.filter((attr) => PROOFED.has(attr.qname)) ?? [];
  const [only, ...more] = t.children;
  return [
    ...noted.map(({ qname }) => ({ kind: 'removeAttribute' as const, element: rPr!, qname })),
    ...(only?.type === 'text' && more.length === 0
      ? [{ kind: 'setValue' as const, node: only, value: written(value) }]
      : [
          ...t.children.map((node) => ({ kind: 'removeChild' as const, parent: t, node })),
          { kind: 'insertChild' as const, parent: t, index: 0, node: newText(written(value)) },
        ]),
  ];
}

/** What a paragraph is to hold and does not yet, each piece after the one before it. */
function placed(a: string, paragraph: XElement, pieces: readonly Piece[]): XmlEdit[] {
  const edits: XmlEdit[] = [];
  let at = paragraph.children.findIndex((one) => one.type === 'element' && one.local === 'pPr') + 1;
  for (const piece of pieces) {
    const there = piece.holder === undefined ? -1 : paragraph.children.indexOf(piece.holder);
    if (there >= 0) {
      at = there + edits.length + 1;
      continue;
    }
    const node = piece.holder ?? newPiece(a, piece);
    edits.push({ kind: 'insertChild', parent: paragraph, index: at, node });
    at += 1;
  }
  return edits;
}

/** Whether a mark would have another look than this if nothing were said of it. */
const mustSay = (
  paragraph: XElement,
  look: XElement | undefined,
  before: XElement | undefined,
): boolean => !sameLook(unsaidLook(paragraph, before), look);

/** A mark's look, said by its paragraph or left unsaid; one that says it already is left as it is. */
function marked(paragraph: XElement, look: XElement | undefined, isSaid: boolean): XmlEdit[] {
  const own = child(paragraph, NS_A, 'endParaRPr');
  if (own === undefined ? !isSaid : sameLook(own, look)) return [];
  const qname = qn(drawingPrefix(paragraph), 'endParaRPr');
  const said = look === undefined ? newElement(qname) : lookAs(qname, look);
  return [
    ...(isSaid ? [insertInOrder(paragraph, said)] : []),
    ...(own === undefined ? [] : [{ kind: 'removeChild' as const, parent: paragraph, node: own }]),
  ];
}

/**
 * Lines in place of the paragraphs they come from, the first of which stays and lends its `a:pPr`.
 * `before` is the look of the mark before them all.
 */
function* rewritten(
  first: XElement,
  others: readonly XElement[],
  lines: readonly Line[],
  before: XElement | undefined,
): Plan {
  const body = first.parent;
  if (body === undefined) return;
  const a = drawingPrefix(first);
  const takenFrom = (parent: XElement) => (node: XElement) => ({
    kind: 'removeChild' as const,
    parent,
    node,
  });
  const staying = new Set(lines[0]?.pieces.map(({ holder }) => holder));
  const held = new Set(lines.flatMap(({ pieces }) => pieces.map(({ holder }) => holder)));
  yield [
    ...lines.flatMap(({ pieces }) => pieces.flatMap(retyped)),
    ...contentsOf(first)
      .filter((one) => !staying.has(one))
      .map(takenFrom(first)),
    ...others.flatMap((paragraph) =>
      contentsOf(paragraph)
        .filter((one) => held.has(one))
        .map(takenFrom(paragraph)),
    ),
    ...others.map(takenFrom(body)),
  ];

  const pPr = child(first, NS_A, 'pPr');
  const added = lines.slice(1).map(() =>
    newElement(
      first.qname,
      first.attributes.map((attr) => newAttribute(attr.qname, attr.value, attr.quote)),
      pPr === undefined ? [] : [cloneOf(pPr)],
    ),
  );
  const at = body.children.indexOf(first) + 1;
  const now = lines.map((line, i) => ({ ...line, paragraph: added[i - 1] ?? first }));
  yield [
    ...added.map((node, i) => ({
      kind: 'insertChild' as const,
      parent: body,
      index: at + i,
      node,
    })),
    ...now.flatMap(({ paragraph, pieces }) => placed(a, paragraph, pieces)),
  ];
  // A blank paragraph says how its mark looks whether or not it must, as PowerPoint has it say.
  yield now.flatMap(({ paragraph, pieces, mark }, i) => {
    const isBlank = pieces.length === 0 && mark !== undefined;
    const previous = i === 0 ? before : lines[i - 1]?.mark;
    return marked(paragraph, mark, isBlank || mustSay(paragraph, mark, previous));
  });
}

/** A cell's text body with nothing in it. */
export const blankBody = (a: string): XElement =>
  newElement(
    qn(a, 'txBody'),
    [],
    ['bodyPr', 'lstStyle', 'p'].map((local) => newElement(qn(a, local))),
  );

/** The text body of a shape or a cell, written for a cell that has none. */
export function* bodyOf(holder: XElement): Plan<XElement> {
  const there = textBody(holder);
  if (there !== undefined) return there;
  if (!is(holder, NS_A, 'tc')) throw new NotEditable('This shape holds no text.');
  const body = blankBody(drawingPrefix(holder));
  yield [insertInOrder(holder, body)];
  return body;
}

/**
 * Replace a text with another, writing only what differs, so that every other character keeps its
 * run and its look. What is after the caret tells Enter ending one paragraph from Enter before the next.
 */
export function* planRetext(holder: XElement, wanted: Paragraphs, after?: Paragraphs): Plan {
  const now = valuesOf(wanted);
  // A cell with no text body says what a blank one does.
  if (now.length === 1 && is(holder, NS_A, 'tc') && textBody(holder) === undefined) return;
  const body = yield* bodyOf(holder);
  const paragraphs = paragraphElements(body);
  const was = rowOf(paragraphs);
  const marks = was.filter(isMark).map(({ look }) => look);
  const change = changeBetween(was, now, after === undefined ? undefined : valuesOf(after));
  const { from, to, typed } = change;
  if (from === to && typed.length === 0) return;

  const paragraphAt = (at: number): number => was.slice(0, at).filter(isMark).length;
  const starts = (at: number): boolean => at === 0 || isMark(was[at - 1]);
  const [first, last] = [paragraphAt(from), paragraphAt(to)];
  const [typedInto, ending] = [first, last].map((at) => paragraphs[at]);
  if (typedInto === undefined || ending === undefined)
    throw new NotEditable('This text body has no paragraph to write into.');
  // A paragraph keeps its mark's look where it said none and now follows another mark.
  if (typed.length === 0 && starts(from) && starts(to)) {
    yield paragraphs
      .slice(first, last)
      .map((node) => ({ kind: 'removeChild' as const, parent: body, node }));
    yield marked(ending, marks[last], mustSay(ending, marks[last], marks[first - 1]));
    return;
  }
  const lines = changedLines(was, change);
  yield* rewritten(typedInto, paragraphs.slice(first + 1, last + 1), lines, marks[first - 1]);
}
