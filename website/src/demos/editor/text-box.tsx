'use client';

import {
  useEffect,
  useRef,
  type ClipboardEvent,
  type DragEvent,
  type FormEvent,
  type KeyboardEvent,
} from 'react';

import type { PlacedText } from '@pptx-studio/render-svg';

import type { Paragraphs } from './edits/text.ts';
import { historyOf } from './keys.ts';
import type { Place, TextLook, TextSetting } from './target.ts';

/** The drawn text of a place: the last of its id, which a layout's shape may share. */
export function drawnText(surface: Element, { id, cell }: Place): SVGGElement | null {
  const of =
    cell === null ? ':not([data-cell])' : `[data-cell="${String(cell.row)},${String(cell.col)}"]`;
  const groups = surface.querySelectorAll<SVGGElement>(`[data-text="${String(id)}"]${of}`);
  return groups[groups.length - 1] ?? null;
}

/** The look drawn text starts in, read off the first `<tspan>` render-svg emitted for it. */
export function drawnLook(surface: Element, place: Place): TextLook | null {
  const span = drawnText(surface, place)?.querySelector('tspan');
  if (span === null || span === undefined) return null;
  return {
    fontFamily: span.getAttribute('font-family') ?? 'sans-serif',
    fontSize: Number(span.getAttribute('font-size') ?? '18'),
    fontWeight: span.getAttribute('font-weight') ?? 'normal',
    fontStyle: span.getAttribute('font-style') ?? 'normal',
    fill: span.getAttribute('fill') ?? 'currentColor',
  };
}

const EMU_PER_POINT = 12700;
const ALIGN = { t: 'start', ctr: 'center', b: 'end' } as const;

/**
 * Where the caret starts: after the text, over all of it, or after what is typed over all of it.
 */
export type Opening = 'end' | 'all' | { readonly typed: string };

/** A paragraph per `<div>`, whose style Enter gives the next one, and a soft break per `<br>`. */
function fill(root: HTMLElement, paragraphs: Paragraphs, looks: TextSetting['paragraphs']): void {
  root.replaceChildren();
  // What is typed once everything is deleted is in no `<div>`.
  root.style.textAlign = looks[0]?.textAlign ?? '';
  for (const [at, segments] of paragraphs.entries()) {
    const block = document.createElement('div');
    Object.assign(block.style, looks[at]);
    segments.forEach((segment, index) => {
      if (index > 0) block.append(document.createElement('br'));
      block.append(document.createTextNode(segment));
    });
    // The last break of a block shows no line, so a line of nothing at its end takes another.
    if (segments.at(-1) === '') block.append(document.createElement('br'));
    root.append(block);
  }
}

/** A soft break is a `<br>`, or under `pre-wrap` the newline Chromium writes instead. */
function segmentsOf(block: Node): string[] {
  const segments = [''];
  const walk = (node: Node): void => {
    if (node.nodeType === Node.TEXT_NODE) {
      (node.textContent ?? '').split('\n').forEach((part, index) => {
        if (index > 0) segments.push('');
        segments[segments.length - 1] += part;
      });
    } else if (node.nodeName === 'BR') {
      segments.push('');
    } else {
      for (const one of node.childNodes) walk(one);
    }
  };
  walk(block);
  if (segments.length > 1 && segments.at(-1) === '') segments.pop();
  return segments;
}

function read(root: HTMLElement): string[][] {
  const paragraphs: string[][] = [];
  let loose: Node[] = [];
  const flushLoose = (): void => {
    if (loose.length === 0) return;
    const holder = document.createElement('div');
    for (const one of loose) holder.append(one.cloneNode(true));
    paragraphs.push(segmentsOf(holder));
    loose = [];
  };
  for (const node of root.childNodes) {
    if (node.nodeName === 'DIV' || node.nodeName === 'P') {
      flushLoose();
      paragraphs.push(segmentsOf(node));
    } else {
      loose.push(node);
    }
  }
  flushLoose();
  return paragraphs.length === 0 ? [['']] : paragraphs;
}

/** The text after the caret, which what was just typed left as it was. */
function afterCaret(root: HTMLElement): string[][] | undefined {
  const selection = window.getSelection();
  if (selection === null || selection.rangeCount === 0) return undefined;
  const { endContainer, endOffset } = selection.getRangeAt(0);
  if (!root.contains(endContainer)) return undefined;
  const rest = document.createRange();
  rest.selectNodeContents(root);
  rest.setStart(endContainer, endOffset);
  const holder = document.createElement('div');
  holder.append(rest.cloneContents());
  return read(holder);
}

/** Which way through its own history the browser took the text, when that is what it did. */
const HISTORY: Partial<Record<string, 'back' | 'on'>> = { historyUndo: 'back', historyRedo: 'on' };

/** Another program's text put in as if typed: a paragraph per line, however it ends its lines. */
function type(text: string): void {
  text.split(/\r\n?|\n/).forEach((line, index) => {
    if (index > 0) document.execCommand('insertParagraph');
    line.split('\v').forEach((segment, at) => {
      if (at > 0) document.execCommand('insertLineBreak');
      if (segment !== '') document.execCommand('insertText', false, segment);
    });
  });
}

/** Of what the browser can do to a text, bold and its like, which nothing here would write down. */
const refuseFormat = (event: InputEvent): void => {
  if (event.inputType.startsWith('format')) event.preventDefault();
};

/** Nothing is dropped into a text: it would come as markup. */
const refuseDrop = (event: DragEvent): void => {
  event.preventDefault();
  event.dataTransfer.dropEffect = 'none';
};

interface TextBoxProps {
  /** What the text is of, for a reader that cannot see where it is. */
  readonly name: string;
  /** The text as laid out, whose turn and column the box takes. */
  readonly text: PlacedText;
  readonly setting: TextSetting;
  readonly look: TextLook;
  readonly initial: Paragraphs;
  readonly opening: Opening;
  /** The text as it is now and what of it is after the caret, and whether undo or redo made it so. */
  readonly onInput: (
    paragraphs: string[][],
    after: string[][] | undefined,
    history: 'back' | 'on' | undefined,
  ) => void;
  readonly onCommit: () => void;
  readonly onCancel: () => void;
  /** An undo or a redo, and whether it was not for this text, which is then closed. */
  readonly onHistory: (way: 'undo' | 'redo') => boolean;
  /** Tab, or Shift and Tab, where there is a next text to go to. */
  readonly onTab?: ((step: 1 | -1) => void) | undefined;
}

/**
 * A shape's or a cell's text, editable where it is drawn.
 *
 * Sits in the same transform as render-svg's text layer - points, turned with
 * the text - over the column its lines are set in, and the drawn text beneath
 * it is hidden while this is open.
 */
export function TextBox({
  name,
  text,
  setting,
  look,
  initial,
  opening,
  onInput,
  onCommit,
  onCancel,
  onHistory,
  onTab,
}: TextBoxProps) {
  const root = useRef<HTMLDivElement>(null);
  const isPasting = useRef(false);
  const { x, y, cx, cy } = text.box;
  const { turnDeg, boxPt, columnPt } = text.block;
  const transform = `translate(${String(x + cx / 2)} ${String(y + cy / 2)}) rotate(${String(turnDeg)}) translate(${String(-cx / 2)} ${String(-cy / 2)}) scale(${String(EMU_PER_POINT)})`;

  useEffect(() => {
    const element = root.current;
    if (element === null) return;
    fill(element, initial, setting.paragraphs);
    element.focus();
    const range = document.createRange();
    range.selectNodeContents(element);
    if (opening === 'end') range.collapse(false);
    const selection = window.getSelection();
    selection?.removeAllRanges();
    selection?.addRange(range);
    if (typeof opening === 'object') document.execCommand('insertText', false, opening.typed);
    element.addEventListener('beforeinput', refuseFormat);
    return () => element.removeEventListener('beforeinput', refuseFormat);
    // Only on open: what is typed afterwards is already in the element.
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  const keys = (event: KeyboardEvent<HTMLDivElement>) => {
    event.stopPropagation();
    // A key that is still choosing a character is the input method's.
    if (event.nativeEvent.isComposing) return;
    if (event.key === 'Escape') {
      event.preventDefault();
      onCancel();
    } else if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
      event.preventDefault();
      onCommit();
    } else if (event.key === 'Tab' && !event.ctrlKey && onTab !== undefined) {
      event.preventDefault();
      onTab(event.shiftKey ? -1 : 1);
    } else {
      const way = historyOf(event.nativeEvent);
      if (way !== null && onHistory(way)) event.preventDefault();
    }
  };

  /** Another window that takes the keys gives them back to the text, which stays open until then. */
  const leave = (): void => {
    if (document.activeElement !== root.current) onCommit();
  };

  const report = (inputType?: string): void => {
    if (root.current === null || isPasting.current) return;
    onInput(read(root.current), afterCaret(root.current), HISTORY[inputType ?? '']);
  };

  const input = ({ nativeEvent }: FormEvent<HTMLDivElement>): void =>
    report(nativeEvent instanceof InputEvent ? nativeEvent.inputType : undefined);

  /** A paste is one change, whichever number of lines it is typed in. */
  const paste = (event: ClipboardEvent<HTMLDivElement>): void => {
    event.preventDefault();
    isPasting.current = true;
    type(event.clipboardData.getData('text/plain'));
    isPasting.current = false;
    report();
  };

  return (
    <g transform={transform}>
      <foreignObject
        x={boxPt.leftPt + columnPt.leftPt}
        y={boxPt.topPt + columnPt.topPt}
        width={Math.max(columnPt.widthPt, look.fontSize)}
        height={Math.max(columnPt.heightPt, look.fontSize)}
        style={{ pointerEvents: 'auto', overflow: 'visible' }}
        onPointerDown={(event) => event.stopPropagation()}
      >
        <div
          style={{
            height: '100%',
            display: 'flex',
            flexDirection: 'column',
            justifyContent: ALIGN[setting.anchor],
            alignItems: setting.centred ? 'center' : 'stretch',
          }}
          onMouseDown={(event) => {
            // A press beside a text that is no wider than its lines leaves the caret where it is.
            if (event.target === event.currentTarget) event.preventDefault();
          }}
        >
          <div
            ref={root}
            contentEditable
            suppressContentEditableWarning
            role="textbox"
            aria-multiline="true"
            aria-label={`Text of ${name}`}
            spellCheck={false}
            onInput={input}
            onKeyDown={keys}
            onPaste={paste}
            onDragOver={refuseDrop}
            onBlur={leave}
            style={{
              // The text is as high as its box at least, so a press above or below its lines is in it.
              flex: '1 0 auto',
              alignContent: ALIGN[setting.anchor],
              outline: 'none',
              fontFamily: look.fontFamily,
              fontSize: look.fontSize,
              fontWeight: look.fontWeight,
              fontStyle: look.fontStyle,
              color: look.fill,
              lineHeight: 1.2,
              whiteSpace: 'pre-wrap',
              overflowWrap: 'break-word',
              caretColor: look.fill,
              minHeight: `${String(look.fontSize * 1.2)}px`,
            }}
          />
        </div>
      </foreignObject>
    </g>
  );
}
