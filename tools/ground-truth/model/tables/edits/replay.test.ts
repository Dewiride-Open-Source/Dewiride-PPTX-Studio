/** The editor's planners against what PowerPoint saved of the same edit to the same cell (C14). */

import { readFileSync } from 'node:fs';

import { describe, expect, it } from 'vitest';

import { mulberry32 } from '../../../../bench/png.ts';
import { repoPath } from '../../../../repo/root.ts';
import {
  aroundCells,
  cellsOf,
  holdingOf,
  predict,
  RIVALS,
  scoresOf,
  spansOf,
  WINNERS,
  type Edited,
  type Question,
} from './models.ts';
import { editOf, slideOf } from './ours.ts';
import { frameXml, type Typing } from './probes.ts';

interface Probe extends Edited {
  readonly id: string;
  readonly asks: Question;
}

const { probes } = JSON.parse(
  readFileSync(repoPath('corpus/ground-truth/cell-edits.json'), 'utf8'),
) as { probes: readonly Probe[] };

describe('the rules of an edit', () => {
  it.each(Object.keys(RIVALS) as Question[])(
    'say what PowerPoint did to every probe of "%s", and no rival of theirs does',
    (question) => {
      const asked = probes.filter(({ asks }) => asks === question);
      const [rule, ...rivals] = [...scoresOf(question, asked).values()];
      expect(asked.length).toBeGreaterThan(0);
      expect(rule).toBe(asked.length);
      expect(rivals).toHaveLength(RIVALS[question].length);
      for (const rival of rivals) expect(rival).toBeLessThan(asked.length);
    },
  );
});

describe('an edit to a cell', () => {
  it.each(probes.map((probe) => [probe.id, probe] as const))(
    '%s leaves what PowerPoint leaves',
    (_, probe) => {
      const [row, col, saved] = probe.saved;
      const { at, slide, misplaced, undone } = editOf(probe.xml, probe.at, probe.edit);

      expect(at).toEqual([row, col]);
      expect(holdingOf(cellsOf(slide)[row]![col]!)).toEqual(holdingOf(saved));
      expect(misplaced).toEqual([]);
      expect(undone).toBe(slideOf(probe.xml));

      const [before, after] = [cellsOf(probe.xml), cellsOf(slide)];
      const written = before[row]!.length > col;
      before.forEach((cells, r) => {
        cells.forEach((markup, c) => {
          if (r === row && c === col) return;
          // A row that has its other cells written has its spans cut to end where it did.
          const from = r === row && !written ? markup.indexOf('>') : 0;
          expect(after[r]![c]!.endsWith(markup.slice(from))).toBe(true);
        });
      });
      if (written) {
        expect(aroundCells(slide)).toBe(aroundCells(slideOf(probe.xml)));
      } else {
        expect(after.map((cells) => cells.length)).toEqual([3, 3, 3]);
        expect(after[row]!.map(spansOf)).toEqual(probe.row);
      }
    },
  );
});

/* -------------------------------------------------------------------------- */
/* any edit at all                                                            */
/* -------------------------------------------------------------------------- */

const LOOKS = [
  '',
  '<a:rPr sz="1200"/>',
  '<a:rPr sz="1200" b="1"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></a:rPr>',
  '<a:rPr sz="1200"><a:hlinkClick r:id="" action="ppaction://hlinkshowjump?jump=nextslide"/></a:rPr>',
];
const PROPERTIES = ['', '<a:pPr algn="ctr"/>', '<a:pPr algn="r"/>'];

/** A cell of a few paragraphs, and an edit whose text is found nowhere in it. */
function anyEdit(seed: number): Omit<Edited, 'saved'> & { readonly cell: string } {
  const random = mulberry32(seed);
  const below = (bound: number): number => Math.floor(random() * bound);
  let letter = 0x61;
  const letters = (count: number): string =>
    Array.from({ length: count }, () => String.fromCodePoint(letter++)).join('');
  const look = (): string => LOOKS[below(LOOKS.length)]!;
  const piece = (): readonly [markup: string, text: string] => {
    const kind = below(6);
    if (kind === 0) return [`<a:br>${look()}</a:br>`, '\v'];
    if (kind === 5) return [`<a:r>${look()}<a:t></a:t></a:r>`, ''];
    const text = letters(kind === 1 ? 1 : 1 + below(3));
    const inner = `${look()}<a:t>${text}</a:t>`;
    return kind === 1
      ? [
          `<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum">${inner}</a:fld>`,
          text,
        ]
      : [`<a:r>${inner}</a:r>`, text];
  };
  const paragraphs = Array.from({ length: 1 + below(3) }, () => {
    const pieces = Array.from({ length: below(4) }, piece);
    const mark =
      below(2) === 0 ? '' : look().replace('rPr', 'endParaRPr').replace('/a:rPr', '/a:endParaRPr');
    const inner = pieces.map(([markup]) => markup).join('');
    return {
      markup: `<a:p>${PROPERTIES[below(3)]!}${inner}${mark}</a:p>`,
      text: pieces.map(([, text]) => text).join(''),
    };
  });
  const body = paragraphs.map(({ markup }) => markup).join('');
  const cell = `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${body}</a:txBody><a:tcPr/></a:tc>`;
  const length = paragraphs.map(({ text }) => text).join('\n').length;
  const from = below(length + 1);
  const to = below(2) === 0 ? from : from + below(length - from + 1);
  const text = Array.from({ length: below(4) }, () => {
    const kind = below(4);
    return kind === 0 ? '\n' : kind === 1 ? '\v' : letters(1);
  }).join('');
  return {
    cell,
    xml: frameXml({ id: `any-${String(seed)}`, cells: { '1,1': cell } }),
    at: [1, 1],
    edit: { kind: 'type', from, to, text },
  };
}

/**
 * Whether what is typed begins as what it is typed over, which its text cannot say was replaced.
 */
const retypes = (was: string, { from, to, text }: Typing): boolean =>
  from !== to && was[from] === text[0];

describe('any typing at all', () => {
  it('leaves what the measured rules say, and undoes to the byte', () => {
    let tried = 0;
    for (let seed = 1; seed <= 1000; seed++) {
      const { cell, xml, at, edit } = anyEdit(seed);
      const held = holdingOf(cell);
      const was = held.paragraphs
        .map(({ pieces }) =>
          pieces
            .map((piece) => (piece.kind === 'br' ? '\v' : piece.kind === 'fld' ? '#' : piece.text))
            .join(''),
        )
        .join('\n');
      if (edit.kind !== 'type' || retypes(was, edit)) continue;
      if (edit.from === edit.to && edit.text === '') continue;
      tried += 1;
      const { slide, misplaced, undone } = editOf(xml, at, edit);
      const where = `seed ${String(seed)}: ${JSON.stringify(edit)} in ${cell}`;
      expect(holdingOf(cellsOf(slide)[1]![1]!), where).toEqual(predict(held, edit, WINNERS));
      expect(misplaced, where).toEqual([]);
      expect(undone, where).toBe(slideOf(xml));
    }
    expect(tried).toBeGreaterThan(750);
  });
});
