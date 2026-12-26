'use client';

import { useCallback, useMemo, useRef, useState } from 'react';

import type { Document } from '@pptx-studio/model';
import { PartStore } from '@pptx-studio/opc';
import type { Frame, Vec } from '@pptx-studio/render-svg';

import type { ReplacedPart } from '@/deck/worker/protocol';
import type { Paragraphs } from './edits/text.ts';
import { Session, withOwnIds, type Outcome } from './session.ts';
import type { Place } from './target.ts';

/** What a render reads of the session, taken from it after every operation. */
interface EditorView extends Outcome {
  readonly document: Document;
  readonly version: number;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
}

/** A session's operations, each of which shows on the page what came of it. */
export interface Editor extends Omit<EditorView, 'document'> {
  /** The deck as it is now; null until it is read. */
  readonly document: Document | null;
  /** Open a step that the operations until `end` accumulate into. */
  readonly begin: (label: string) => void;
  readonly end: () => void;
  /** Whether the open step has a change to undo, or to redo. */
  readonly holds: (way: 'undo' | 'redo') => boolean;
  /** Undo the open step and close it. */
  readonly cancel: () => void;
  readonly move: (partName: string, id: number, frame: Frame, step: Vec) => void;
  readonly recolour: (partName: string, place: Place, hex: string) => void;
  readonly recolourText: (partName: string, place: Place, hex: string) => void;
  /** The text a place is to hold, and what of it is after the caret when that is known. */
  readonly retext: (partName: string, place: Place, text: Paragraphs, after?: Paragraphs) => void;
  /** Take typing back, or on again, to where it was this text; false where it never was. */
  readonly retrace: (way: 'back' | 'on', text: Paragraphs) => boolean;
  /** Whether the shape is gone. */
  readonly remove: (partName: string, id: number) => boolean;
  readonly undo: () => void;
  readonly redo: () => void;
  readonly replaced: () => readonly ReplacedPart[];
}

/** An editing session over one deck, which is the same one for as long as the caller is mounted. */
export function useEditor(bytes: Uint8Array | null, base: Document | null): Editor {
  const session = useRef<Session | null>(null);
  const [view, setView] = useState<EditorView | null>(null);
  const opened = useMemo(
    () => (base === null ? null : { ...base, slides: base.slides.map(withOwnIds) }),
    [base],
  );

  const run = useCallback(
    (operation: (live: Session) => Outcome | null): Outcome | null => {
      if (bytes === null || opened === null) return null;
      const live = (session.current ??= new Session(PartStore.open(bytes), opened));
      const outcome = operation(live);
      if (outcome === null) return null;
      const { document, canUndo, canRedo } = live;
      setView((was) => {
        const version = (was?.version ?? 0) + 1;
        return { ...outcome, document, canUndo, canRedo, version };
      });
      return outcome;
    },
    [bytes, opened],
  );

  return useMemo(
    () => ({
      document: view?.document ?? opened,
      version: view?.version ?? 0,
      canUndo: view?.canUndo ?? false,
      canRedo: view?.canRedo ?? false,
      said: view?.said ?? null,
      refused: view?.refused ?? null,
      begin: (label) => void run((live) => live.begin(label)),
      end: () => void run((live) => live.end()),
      holds: (way) => session.current?.holds(way) ?? false,
      cancel: () => void run((live) => live.cancel()),
      move: (...args) => void run((live) => live.move(...args)),
      recolour: (...args) => void run((live) => live.recolour(...args)),
      recolourText: (...args) => void run((live) => live.recolourText(...args)),
      retext: (...args) => void run((live) => live.retext(...args)),
      retrace: (...args) => run((live) => live.retrace(...args)) !== null,
      remove: (...args) => run((live) => live.remove(...args))?.refused === null,
      undo: () => void run((live) => live.undo()),
      redo: () => void run((live) => live.redo()),
      replaced: () => session.current?.replaced() ?? [],
    }),
    [view, opened, run],
  );
}
