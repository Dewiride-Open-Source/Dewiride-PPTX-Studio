/**
 * What each reading of an edit says a cell holds afterwards, and what a cell's markup says it holds.
 *
 * A cell's text is read as a row of characters, each in a look of its own: a line break and a
 * paragraph's mark are characters too, and `a:endParaRPr` is the look of a mark.
 */

import type { Edit, Typing } from './probes.ts';

export type Question =
  | 'over'
  | 'caret'
  | 'mark'
  | 'joined'
  | 'blank'
  | 'link'
  | 'fill'
  | 'colour'
  | 'covered'
  | 'missing'
  | 'silent'
  | 'textless'
  | 'short';

/** A run, a line break or a field, by the markup of its properties and its text, bar a field's. */
export interface Piece {
  readonly kind: 'r' | 'br' | 'fld';
  readonly look: string;
  readonly text: string;
}

export interface Paragraph {
  readonly pPr: string;
  /** Neighbouring runs of one look are one. */
  readonly pieces: readonly Piece[];
  /** The look of its mark: `a:endParaRPr`'s, or its last piece's; with neither it is `silent`. */
  readonly mark: string;
}

export interface Holding {
  readonly fill: string;
  readonly paragraphs: readonly Paragraph[];
}

/** A table, the position edited, the edit, and the one cell PowerPoint changed, as it saved it. */
export interface Edited {
  readonly xml: string;
  readonly at: readonly [row: number, col: number];
  readonly edit: Edit;
  readonly saved: readonly [row: number, col: number, markup: string];
  /** What each cell of the edited row says of merges, where the row was written short. */
  readonly row?: readonly string[] | undefined;
}

/* -------------------------------------------------------------------------- */
/* reading markup                                                             */
/* -------------------------------------------------------------------------- */

/** No properties at all. */
const PLAIN = '|';

const element = (name: string): RegExp =>
  new RegExp(`<a:(${name})((?: [^>]*?)?)(?:/>|>([\\s\\S]*?)</a:\\1>)`, 'g');
const first = (markup: string, name: string): RegExpExecArray | null => element(name).exec(markup);

/** What PowerPoint notes on a run for its proofing, which says nothing of how it looks. */
const PROOFING = / (?:lang|dirty|err|smtClean)="[^"]*"/g;

function lookOf(holder: string, name = 'rPr'): string {
  const [, , attrs = '', inner = ''] = first(holder, name) ?? [];
  return `${attrs.replace(PROOFING, '').trim()}|${inner}`;
}

/** Every cell of a table's markup by row, each as its `a:tc`. */
export function cellsOf(table: string): readonly (readonly string[])[] {
  return [...table.matchAll(element('tr'))].map(([row]) =>
    [...row.matchAll(element('tc'))].map(([cell]) => cell),
  );
}

/** What a cell says of merges. */
export const spansOf = (cell: string): string => (first(cell, 'tc')?.[2] ?? '').trim();

/** A table's markup with every cell emptied: its grid, its rows and its properties. */
export const aroundCells = (table: string): string => table.replace(element('tc'), '<a:tc/>');

function joined(pieces: readonly Piece[]): readonly Piece[] {
  const out: Piece[] = [];
  for (const piece of pieces) {
    const last = out.at(-1);
    if (piece.kind !== 'r' || last?.kind !== 'r' || last.look !== piece.look) out.push(piece);
    else out[out.length - 1] = { ...last, text: last.text + piece.text };
  }
  return out;
}

const unescaped = (text: string): string =>
  text.replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&amp;', '&');

export function holdingOf(cell: string, { silent, textless }: Rules = WINNERS): Holding {
  const [, , , tcPr = ''] = first(cell, 'tcPr') ?? [];
  const fill = tcPr.replace(element('ln[A-Za-z]+'), '');
  const [, , , body = ''] = first(cell, 'txBody') ?? [];
  let before = PLAIN;
  const paragraphs = [...body.matchAll(element('p'))].map(([paragraph]): Paragraph => {
    const all = [...paragraph.matchAll(element('r|br|fld'))].map(([piece, kind]): Piece => ({
      kind: kind as Piece['kind'],
      look: lookOf(piece),
      text: kind === 'fld' ? '' : unescaped(first(piece, 't')?.[3] ?? ''),
    }));
    const pieces = all.filter(
      ({ kind, text }) => kind !== 'r' || text !== '' || textless === 'run',
    );
    const written = first(paragraph, 'endParaRPr') !== null;
    const last = pieces.at(-1)?.look;
    const mark = written ? lookOf(paragraph, 'endParaRPr') : (last ?? before);
    if (silent === 'mark') before = mark;
    if (silent === 'run') before = last ?? before;
    return { pPr: first(paragraph, 'pPr')?.[0] ?? '', pieces: joined(pieces), mark };
  });
  return { fill, paragraphs };
}

/* -------------------------------------------------------------------------- */
/* the rules                                                                  */
/* -------------------------------------------------------------------------- */

export interface Rules {
  /**
   * Whose look text takes that is typed over a selection: its first character's, its first run's …
   */
  readonly over: 'first' | 'firstRun' | 'last' | 'before';
  /** Whose look text takes at a caret: the character's before it in the paragraph, or after it. */
  readonly caret: 'before' | 'after' | 'mark';
  /** Whether a mark is a character like the rest, or belongs to its paragraph whatever is typed. */
  readonly mark: 'character' | 'own';
  /**
   * Whose properties what is left of several paragraphs has: the first's, unless they went whole.
   */
  readonly joined: 'whole' | 'first' | 'last';
  /**
   * What a line of no text leaves: its mark's look, an empty run, or the mark as it was written.
   */
  readonly blank: 'mark' | 'run' | 'bare';
  /**
   * Whether a link takes in what is typed: unless unlinked text follows, or it is typed over whole.
   */
  readonly link: 'followed' | 'whole' | 'always';
  /** Whether a new fill keeps the transparency of the one it replaces. */
  readonly fill: 'alpha' | 'opaque';
  /** What a colour over the whole text reaches. */
  readonly colour: 'all' | 'runs' | 'noMark';
  /** Where an edit at a position a merge covers goes. */
  readonly covered: 'anchor' | 'own';
  /** What an edit does where there is no `a:txBody`, or no `a:tc`: write one, or nothing. */
  readonly missing: 'written' | 'refused';
  /** The look of a blank paragraph's mark that says none: the mark's before it, or its run's. */
  readonly silent: 'mark' | 'run' | 'plain';
  /** What an `a:r` of no text is: nothing at all, or a run whose look its paragraph's mark has. */
  readonly textless: 'nothing' | 'run';
  /**
   * What the cells a row lacks are written as: covered where a merge covers them, with no span past
   * the ones the row had; all of them plain; or with such a span as it was.
   */
  readonly short: 'merged' | 'plain' | 'spanned';
}

export const WINNERS: Rules = {
  over: 'first',
  caret: 'before',
  mark: 'character',
  joined: 'whole',
  blank: 'mark',
  link: 'followed',
  fill: 'alpha',
  colour: 'all',
  covered: 'anchor',
  missing: 'written',
  silent: 'mark',
  textless: 'nothing',
  short: 'merged',
};

export const RIVALS: { readonly [Q in Question]: readonly Rules[Q][] } = {
  over: ['firstRun', 'last', 'before'],
  caret: ['after', 'mark'],
  mark: ['own'],
  joined: ['first', 'last'],
  blank: ['run', 'bare'],
  link: ['whole', 'always'],
  fill: ['opaque'],
  colour: ['runs', 'noMark'],
  covered: ['own'],
  missing: ['refused'],
  silent: ['run', 'plain'],
  textless: ['run'],
  short: ['plain', 'spanned'],
};

/* -------------------------------------------------------------------------- */
/* typing                                                                     */
/* -------------------------------------------------------------------------- */

interface Character {
  readonly kind: Piece['kind'] | 'mark';
  readonly value: string;
  readonly look: string;
  /** Of a paragraph's mark: its properties, and whether its look is an `a:endParaRPr`'s. */
  readonly pPr?: string;
  readonly written?: boolean;
}

const EMPTY: Paragraph = { pPr: '', pieces: [], mark: PLAIN };

function charactersOf(paragraphs: readonly Paragraph[]): Character[] {
  return paragraphs.flatMap(({ pPr, pieces, mark }) => [
    ...pieces.flatMap(({ kind, look, text }): Character[] =>
      kind === 'r'
        ? [...text].map((value) => ({ kind, value, look }))
        : [{ kind, value: kind === 'br' ? '\v' : '', look }],
    ),
    { kind: 'mark', value: '\n', look: mark, pPr, written: mark !== pieces.at(-1)?.look },
  ]);
}

function paragraphsOf(characters: readonly Character[], rules: Rules): Paragraph[] {
  const out: Paragraph[] = [];
  let pieces: Piece[] = [];
  for (const { kind, value, look, pPr = '', written } of characters) {
    if (kind !== 'mark') {
      pieces.push({ kind, look, text: kind === 'r' ? value : '' });
      continue;
    }
    const blank = pieces.length === 0;
    if (blank && rules.blank === 'run') pieces.push({ kind: 'r', look, text: '' });
    const lost = blank && rules.blank === 'bare' && written !== true;
    out.push({ pPr, pieces: joined(pieces), mark: lost ? PLAIN : look });
    pieces = [];
  }
  return out;
}

/** A link, on a click or on a hover. */
const LINK = /<a:hlink(?:Click|MouseOver) [^>]*\/>/;

/** The look of what is typed at `from`, over the characters up to `to`. */
function typedLook(
  characters: readonly Character[],
  from: number,
  to: number,
  rules: Rules,
): string {
  const over = characters.slice(from, to);
  const mark = characters.slice(from).find(({ kind }) => kind === 'mark');
  const before = characters[from - 1]?.kind === 'mark' ? undefined : characters[from - 1];
  const next = characters[from];
  if (over.length === 0) {
    return { before: before ?? next, after: next, mark }[rules.caret]?.look ?? PLAIN;
  }
  const run = over.find(({ kind }) => kind === 'r');
  const found = { first: over[0], firstRun: run, last: over.at(-1), before: before ?? next };
  const look = found[rules.over]?.look ?? mark?.look ?? PLAIN;
  return look;
}

/** Whether what is typed between two characters is out of the link whose look it takes. */
function unlinked(
  characters: readonly Character[],
  from: number,
  to: number,
  rules: Rules,
): boolean {
  const next = characters[to];
  if (rules.link === 'followed') return next?.kind !== 'mark' && !LINK.test(next?.look ?? '');
  const beside = [characters[from - 1], next].some((one) => LINK.test(one?.look ?? ''));
  return rules.link === 'whole' && to > from && !beside;
}

const isMark = (one: Character | undefined): boolean => one?.kind === 'mark';

function typed(
  was: readonly Paragraph[],
  { from, to: end, text }: Typing,
  rules: Rules,
): Paragraph[] {
  const characters = charactersOf(was);
  const to = end ?? characters.length - 1;
  const copied = typedLook(characters, from, to, rules);
  const look = unlinked(characters, from, to, rules) ? copied.replace(LINK, '') : copied;
  const { pPr = '' } = characters.slice(from).find(isMark) ?? {};
  const typing = [...text].map((value): Character => {
    if (value === '\n') return { kind: 'mark', value, look, pPr };
    return { kind: value === '\v' ? 'br' : 'r', value, look };
  });

  const rest = characters.slice(to);
  const ending = rest.findIndex(isMark);
  const mark = rest[ending];
  if (mark === undefined) throw new Error('a text ends in a mark');
  const several = characters.slice(from, to).some(isMark);
  const starts = (at: number): boolean => at === 0 || isMark(characters[at - 1]);
  const whole = text === '' && several && starts(from) && starts(to);
  const own = rules.joined === 'last' ? several : rules.joined === 'whole' && whole;
  rest[ending] = own ? mark : { ...mark, pPr };

  if (rules.mark === 'own') {
    // The other reading: the mark that ended the paragraph typed into still does.
    const { look: kept = PLAIN } = characters.slice(from).find(isMark) ?? {};
    const added = typing.findIndex(isMark);
    if (added < 0) rest[ending] = { ...mark, pPr, look: kept };
    else {
      typing[added] = { kind: 'mark', value: '\n', look: kept, pPr };
      rest[ending] = { ...mark, pPr, look };
    }
  }
  return paragraphsOf([...characters.slice(0, from), ...typing, ...rest], rules);
}

/* -------------------------------------------------------------------------- */
/* painting                                                                   */
/* -------------------------------------------------------------------------- */

const solidOf = (hex: string, inner = ''): string =>
  `<a:solidFill><a:srgbClr val="${hex}"${inner === '' ? '/>' : `>${inner}</a:srgbClr>`}</a:solidFill>`;
const paint = (look: string, hex: string): string =>
  look.replace(/\|(?:<a:solidFill>[\s\S]*?<\/a:solidFill>)?/, `|${solidOf(hex)}`);

function coloured({ pPr, pieces, mark }: Paragraph, hex: string, rules: Rules): Paragraph {
  const reached = (kind: Piece['kind']): boolean => rules.colour !== 'runs' || kind === 'r';
  return {
    pPr,
    pieces: pieces.map((one) => (reached(one.kind) ? { ...one, look: paint(one.look, hex) } : one)),
    mark: rules.colour === 'all' ? paint(mark, hex) : mark,
  };
}

/** What the cell holds after the edit, under one reading of it. */
export function predict(was: Holding, edit: Edit, rules: Rules): Holding {
  const paragraphs = was.paragraphs.length === 0 ? [EMPTY] : was.paragraphs;
  if (edit.kind === 'type') return { fill: was.fill, paragraphs: typed(paragraphs, edit, rules) };
  if (edit.kind === 'colour') {
    const all = paragraphs.map((one) => coloured(one, edit.hex, rules));
    return {
      fill: was.fill,
      paragraphs: all.map((one) => ({ ...one, pieces: joined(one.pieces) })),
    };
  }
  const alpha = rules.fill === 'alpha' ? (/<a:alpha [^>]*>/.exec(was.fill)?.[0] ?? '') : '';
  return { fill: solidOf(edit.hex, alpha), paragraphs };
}

/* -------------------------------------------------------------------------- */
/* rows written short                                                         */
/* -------------------------------------------------------------------------- */

const spanIn = (cell: string, name: 'gridSpan' | 'rowSpan'): number =>
  Number(new RegExp(`${name}="(\\d+)"`).exec(spansOf(cell))?.[1] ?? 1);

/** How many columns a row's cell covers: none past the last one the row writes (C7). */
const widthOf = (cells: readonly string[], col: number): number =>
  Math.min(spanIn(cells[col] ?? '', 'gridSpan'), cells.length - col);

/** What a position says that a cell of a row above covers, or nothing where none does. */
function coveredBy(above: readonly (readonly string[])[], row: number, col: number): string {
  for (const [r, cells] of above.entries()) {
    for (const [c, cell] of cells.entries()) {
      const wide = widthOf(cells, c);
      if (r + spanIn(cell, 'rowSpan') <= row || c > col || c + wide <= col) continue;
      if (c < col) return 'hMerge="1" vMerge="1"';
      return `${wide > 1 ? `gridSpan="${String(wide)}" ` : ''}vMerge="1"`;
    }
  }
  return '';
}

/** What each cell of a row says of merges once it has one to a column. */
export function completed(table: string, row: number, { short }: Rules = WINNERS): string[] {
  const rows = cellsOf(table);
  const written = rows[row] ?? [];
  return (rows[0] ?? []).map((_, col) => {
    const cell = written[col];
    if (cell === undefined) return short === 'plain' ? '' : coveredBy(rows.slice(0, row), row, col);
    const wide = widthOf(written, col);
    const cut = wide > 1 ? `gridSpan="${String(wide)}"` : '';
    return short === 'spanned'
      ? spansOf(cell)
      : spansOf(cell)
          .replace(/gridSpan="\d+"/, cut)
          .trim();
  });
}

/* -------------------------------------------------------------------------- */
/* scoring                                                                    */
/* -------------------------------------------------------------------------- */

const same = (a: unknown, b: unknown): boolean => JSON.stringify(a) === JSON.stringify(b);

/** What a position of a table holds, or null where it has no such cell. */
export function heldAt(
  table: string,
  row: number,
  col: number,
  rules: Rules = WINNERS,
): Holding | null {
  const markup = cellsOf(table)[row]?.[col];
  return markup === undefined ? null : holdingOf(markup, rules);
}

/** The position that takes an edit: the first of the merge that covers it, or itself. */
function takerOf(xml: string, [row, col]: Edited['at']): readonly [number, number] {
  for (const [r, cells] of cellsOf(xml).entries()) {
    for (const [c, cell] of cells.entries()) {
      const covers = r + spanIn(cell, 'rowSpan') > row && c + widthOf(cells, c) > col;
      if (r <= row && c <= col && covers && !/Merge="1"/.test(spansOf(cell))) return [r, c];
    }
  }
  return [row, col];
}

/** Whether a reading of an edit leaves the table as PowerPoint did. */
export function fits(probe: Edited, rules: Rules): boolean {
  const { xml, at, edit, row: spans } = probe;
  const [row, col, markup] = probe.saved;
  if (spans !== undefined && !same(completed(xml, at[0], rules), spans)) return false;
  if (!same(rules.covered === 'anchor' ? takerOf(xml, at) : at, [row, col])) return false;
  const was = heldAt(xml, row, col, rules);
  const incomplete = was === null || was.paragraphs.length === 0;
  if (incomplete && rules.missing === 'refused') return false;
  const wanted = predict(was ?? { fill: '', paragraphs: [] }, edit, rules);
  return same(wanted, holdingOf(markup));
}

/** How many of the probes that ask a question each reading of it fits, the winner first. */
export function scoresOf(
  question: Question,
  asked: readonly Edited[],
): ReadonlyMap<string, number> {
  return new Map(
    [WINNERS[question], ...RIVALS[question]].map((reading) => {
      const rules: Rules = { ...WINNERS, [question]: reading };
      return [reading, asked.filter((probe) => fits(probe, rules)).length];
    }),
  );
}
