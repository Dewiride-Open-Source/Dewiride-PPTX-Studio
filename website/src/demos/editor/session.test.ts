/** An editing session over a deck: its steps and gestures, and where a move takes a shape. */

import assert from 'node:assert/strict';
import { describe, it } from 'node:test';

import { framePoint, type Placed, type Vec } from '@pptx-studio/render-svg';

import { withOwnIds } from './session.ts';
import { stepWithin } from './target.ts';
import { PART, box, cell, group, opened, run, table, text } from './testing/slide.ts';

const TWO_LOOKS = `<a:p>${run('bold ', ' b="1"')}${run('italic', ' i="1"')}</a:p>`;

const whole = (id: number) => ({ id, cell: null });

describe('a step', () => {
  it('is taken back to the byte, and done again', () => {
    const { session, source, now } = opened(text(2, 'Note', TWO_LOOKS));
    const steps = [
      () => session.recolour(PART, whole(2), '#e8453c'),
      () => session.recolourText(PART, whole(2), '#2fa869'),
      () => session.retext(PART, whole(2), [['new']]),
      () => session.remove(PART, 2),
    ];
    const texts = [source];
    for (const step of steps) {
      assert.equal(step()?.refused, null);
      texts.push(now());
    }
    assert.equal(new Set(texts).size, 5);
    for (const was of texts.toReversed().slice(1)) {
      assert.equal(session.undo()?.refused, null);
      assert.equal(now(), was);
    }
    assert.equal(session.canUndo, false);
    assert.equal(session.undo(), null);
    for (const next of texts.slice(1)) {
      assert.equal(session.redo()?.refused, null);
      assert.equal(now(), next);
    }
    assert.equal(session.canRedo, false);
    assert.equal(session.redo(), null);
  });

  it('says what it did and what of it was undone, naming a cell by its row and column', () => {
    const { session } = opened(text(2, 'Note', TWO_LOOKS), table(3, [cell('<a:p/>').repeat(3)]));
    const inTable = { id: 3, cell: { row: 0, col: 1 } };
    assert.equal(session.canUndo, false);
    assert.equal(session.recolour(PART, whole(2), '#e8453c')?.said, 'Filled Note #E8453C');
    assert.equal(session.canUndo, true);
    assert.equal(session.undo()?.said, 'Undid: Filled Note #E8453C');
    assert.equal(session.redo()?.said, 'Redid: Filled Note #E8453C');
    assert.equal(session.retext(PART, inTable, [['x']])?.said, 'Retyped row 1, column 2 of Table');
    assert.equal(
      session.recolourText(PART, inTable, '#2fa869')?.said,
      'Coloured the text of row 1, column 2 of Table #2FA869',
    );
    assert.equal(session.remove(PART, 3)?.said, 'Deleted Table');
  });

  it('leaves nothing to do again once another is done', () => {
    const { session, find } = opened(text(2, 'Note', TWO_LOOKS));
    const others = [
      () => {
        session.begin('Moved Note');
        session.move(PART, 2, find(2).frame, { x: 10, y: 0 });
        session.end();
      },
      () => session.remove(PART, 2),
    ];
    for (const other of others) {
      session.recolour(PART, whole(2), '#e8453c');
      session.undo();
      assert.equal(session.canRedo, true);
      other();
      assert.equal(session.canRedo, false);
    }
  });

  it('leaves the rest of the deck as it was read', () => {
    const { session } = opened(text(2, 'Note', TWO_LOOKS));
    const { slides: was, ...deck } = session.document;
    session.recolour(PART, whole(2), '#e8453c');
    const { slides: now, ...rest } = session.document;
    assert.deepEqual(rest, deck);
    assert.deepEqual(now.slice(1), was.slice(1));
    assert.notDeepEqual(now[0], was[0]);
  });

  it('that is refused changes nothing and says why', () => {
    const { session, source, now } = opened(
      text(2, 'Note', TWO_LOOKS),
      table(3, [cell('<a:p/>').repeat(3)]),
    );
    const { slides } = session.document;
    const LAYOUT = '/ppt/slideLayouts/slideLayout2.xml';
    const first = { row: 0, col: 0 };
    for (const [outcome, why] of [
      [
        session.recolour(PART, whole(3), '#e8453c'),
        'A chart or a diagram is preserved as it is; colour a cell of a table.',
      ],
      [
        session.recolour(PART, { id: 3, cell: { row: 7, col: 0 } }, '#e8453c'),
        'This table has no such row.',
      ],
      [session.retext(PART, whole(3), [['x']]), 'This shape holds no text.'],
      [session.retext(PART, { id: 2, cell: first }, [['x']]), 'This frame holds no table.'],
      [session.remove(PART, 9), `No shape #9 on ${PART}.`],
      [session.remove(LAYOUT, 2), `No shape #2 on ${LAYOUT}.`],
    ] as const) {
      assert.deepEqual(outcome, { said: null, refused: why });
    }
    assert.equal(now(), source);
    assert.deepEqual(session.document.slides, slides);
    assert.equal(session.canUndo, false);
    assert.deepEqual(session.replaced(), []);
  });

  it('that would change nothing is none, and writes no part', () => {
    const { session, source, now } = opened(
      table(3, [cell(`<a:p>${run('a')}</a:p>`), cell('<a:p/>').repeat(3)]),
    );
    // Of a row that ends early the rest is written only for something to put in it.
    for (const [row, col, words] of [
      [0, 0, 'a'],
      [0, 2, ''],
      [1, 1, ''],
    ] as const) {
      assert.equal(session.retext(PART, { id: 3, cell: { row, col } }, [[words]]), null);
    }
    assert.equal(now(), source);
    assert.deepEqual(session.replaced(), []);
  });

  it('may be to empty a cell', () => {
    const { session, now } = opened(table(3, [cell(`<a:p>${run('a')}</a:p>`).repeat(3)]));
    const emptied = session.retext(PART, { id: 3, cell: { row: 0, col: 0 } }, [['']]);
    assert.equal(emptied?.said, 'Retyped row 1, column 1 of Table');
    assert.equal(now().split('<a:t>a</a:t>').length - 1, 2);
  });

  it('writes the one part it is in', () => {
    const { session, now } = opened(text(2, 'Note', TWO_LOOKS));
    session.remove(PART, 2);
    const [written, ...others] = session.replaced();
    assert.deepEqual(others, []);
    assert.equal(written?.part, PART);
    assert.equal(new TextDecoder().decode(written.bytes), now());
  });
});

describe('a gesture', () => {
  it('is one step, whatever number of changes it takes', () => {
    const { session, source, now } = opened(text(2, 'Note', '<a:p/>'));
    session.begin('Retyped Note');
    for (const typed of ['w', 'wo', 'wor', 'word'])
      assert.equal(session.retext(PART, whole(2), [[typed]], [['']])?.said, 'Retyped Note');
    assert.equal(session.canUndo, false);
    assert.equal(session.end()?.said, 'Retyped Note');
    const typed = now();
    assert.ok(typed.includes('<a:t>word</a:t>'));
    session.undo();
    assert.equal(now(), source);
    session.redo();
    assert.equal(now(), typed);
  });

  it('is no step when it changed nothing', () => {
    const { session } = opened(text(2, 'Note', TWO_LOOKS));
    session.begin('Retyped Note');
    session.retext(PART, whole(2), [['bold italic']]);
    assert.equal(session.end(), null);
    assert.equal(session.canUndo, false);
  });

  it('is put back whole when it is cancelled', () => {
    const { session, source, now } = opened(text(2, 'Note', TWO_LOOKS));
    session.begin('Moved Note');
    session.move(PART, 2, opened(text(2, 'Note', '')).find(2).frame, { x: 10, y: 0 });
    assert.notEqual(now(), source);
    assert.equal(session.cancel()?.said, 'Cancelled Moved Note');
    assert.equal(now(), source);
    assert.equal(session.canUndo, false);
    assert.equal(session.cancel(), null);
  });

  it('ends where another begins, and before anything is undone', () => {
    const { session, source, now, find } = opened(text(2, 'Note', TWO_LOOKS));
    const { frame } = find(2);
    session.begin('Moved Note');
    session.move(PART, 2, frame, { x: 10, y: 0 });
    const moved = now();
    assert.equal(session.begin('Filled Note')?.said, 'Moved Note');
    assert.equal(session.recolour(PART, whole(2), '#e8453c')?.said, 'Filled Note');
    assert.equal(session.undo()?.said, 'Undid: Filled Note');
    assert.equal(now(), moved);
    session.undo();
    assert.equal(now(), source);
  });
});

describe('typing the browser takes back', () => {
  const typing = () => {
    const all = opened(text(2, 'Note', TWO_LOOKS));
    all.session.begin('Retyped Note');
    const type = (words: string): string => {
      all.session.retext(PART, whole(2), [[words]], [['']]);
      return all.now();
    };
    return { ...all, type };
  };

  it('has its looks back, however much is taken back at once, and on again', () => {
    const { session, source, now, type } = typing();
    type('bold ital');
    type('bold');
    const last = type('bo');
    assert.equal(session.retrace('back', [['bold italic']])?.said, 'Retyped Note');
    assert.equal(now(), source);
    session.retrace('on', [['bo']]);
    assert.equal(now(), last);
    session.end();
    session.undo();
    assert.equal(now(), source);
  });

  it('goes to the last time the text was this one', () => {
    const { session, now, type } = typing();
    const first = type('bold');
    type('bolder');
    const again = type('bold');
    type('bold!');
    session.retrace('back', [['bold']]);
    assert.equal(now(), again);
    session.retrace('back', [['bolder']]);
    session.retrace('back', [['bold']]);
    assert.equal(now(), first);
  });

  it('is nothing for a text the step never held, and once something else is typed', () => {
    const { session, now, type } = typing();
    const typed = type('bold');
    assert.equal(session.retrace('back', [['something else']]), null);
    assert.equal(session.retrace('on', [['bold italic']]), null);
    assert.equal(now(), typed);
    session.retrace('back', [['bold italic']]);
    type('bold italics');
    assert.equal(session.retrace('on', [['bold']]), null);
  });

  it('is there to be taken back or made again for as long as the step is open', () => {
    const { session, type } = typing();
    const held = () => [session.holds('undo'), session.holds('redo')];
    assert.deepEqual(held(), [false, false]);
    type('bold');
    assert.deepEqual(held(), [true, false]);
    type('bo');
    session.retrace('back', [['bold']]);
    assert.deepEqual(held(), [true, true]);
    session.retrace('back', [['bold italic']]);
    assert.deepEqual(held(), [false, true]);
    session.retrace('on', [['bo']]);
    assert.deepEqual(held(), [true, false]);
    session.end();
    assert.deepEqual([...held(), session.canUndo], [false, false, true]);
  });

  it('leaves no step when all of it is taken back', () => {
    const { session, source, now, type } = typing();
    type('bold');
    session.retrace('back', [['bold italic']]);
    assert.equal(session.end(), null);
    assert.equal(session.canUndo, false);
    assert.equal(now(), source);
    assert.equal(session.retrace('on', [['bold']]), null);
    session.begin('Retyped Note');
    type('bold');
    session.retrace('back', [['bold italic']]);
    assert.equal(session.cancel(), null);
  });
});

describe('a move', () => {
  it('within a gesture is all of the way from where that began', () => {
    const { session, find } = opened(text(2, 'Note', TWO_LOOKS));
    const { frame } = find(2);
    session.begin('Moved Note');
    for (const x of [10.4, 20.8, 31.2]) session.move(PART, 2, frame, { x, y: -x });
    session.end();
    assert.deepEqual([find(2).frame.x, find(2).frame.y], [100 + 31, 200 - 31]);
  });

  /** Where a shape's middle is on the slide. */
  const middle = ({ frame }: Placed): Vec =>
    framePoint(frame, { x: frame.cx / 2, y: frame.cy / 2 });
  const inner = text(9, 'Inside', '<a:p/>', {
    at: box(3_000_000, 2_000_000, 800_000, 400_000),
  });
  const children = (x: number, y: number, cx: number, cy: number): string =>
    box(x, y, cx, cy).replace('a:off', 'a:chOff').replace('a:ext', 'a:chExt');
  const held = (id: number, turned: string, shape: string, scale = 1): string =>
    group(
      id,
      turned,
      box(1_000_000, 500_000, 6_000_000 * scale, 4_000_000),
      children(1_500_000, 250_000, 6_000_000, 4_000_000 * scale),
      shape,
    );
  const GROUPS: Readonly<Record<string, string>> = {
    'in no group': inner,
    'in a group': held(2, '', inner),
    'in a scaled group': held(2, '', inner, 0.5),
    'in a mirrored group': held(2, ' flipH="1"', inner),
    'in a group turned a quarter': held(2, ' rot="5400000"', inner, 2),
    'in a group upside down and mirrored': held(2, ' rot="10800000" flipV="1"', inner, 1.5),
    'in a slanted group of a scaled, mirrored one': held(
      2,
      ' flipH="1"',
      held(3, ' rot="1800000"', inner, 0.75),
      1.25,
    ),
    'in a mirrored group of a slanted one': held(
      2,
      ' rot="-2700000" flipV="1"',
      held(3, ' flipH="1" flipV="1"', inner, 2),
    ),
    'in a group with no extent of its own children': group(
      2,
      ' flipH="1"',
      box(1_000_000, 500_000, 6_000_000, 4_000_000),
      '',
      inner,
    ),
  };

  for (const [where, markup] of Object.entries(GROUPS)) {
    it(`follows the pointer ${where}`, () => {
      const { session, placed, find } = opened(markup);
      const all = placed();
      const was = find(9, all);
      const step = stepWithin(all, was, 250_000, -130_000);
      session.move(PART, 9, was.frame, step);
      const [from, to] = [middle(was), middle(find(9))];
      // Rounded to its group's whole units, of two EMU at the most, a position is one off each way.
      assert.ok(Math.abs(to.x - from.x - 250_000) < 1.5, `${String(to.x - from.x)} across`);
      assert.ok(Math.abs(to.y - from.y + 130_000) < 1.5, `${String(to.y - from.y)} down`);
    });
  }

  it('of a shape in a group of no width or height goes as far as the slide does', () => {
    for (const [cx, cy, step] of [
      [0, 1000, { x: 70, y: 35 }],
      [1000, 0, { x: 35, y: 70 }],
    ] as const) {
      const { placed, find } = opened(
        group(2, '', box(0, 0, cx, cy), children(0, 0, 500, 500), inner),
      );
      const all = placed();
      assert.deepEqual(stepWithin(all, find(9, all), 70, 70), step);
    }
  });
});

describe('two shapes with one id', () => {
  const pair = () =>
    opened(
      text(7, 'First', `<a:p>${run('first')}</a:p>`),
      group(4, '', box(0, 0, 10, 10), '', text(7, 'Second', `<a:p>${run('second')}</a:p>`)),
      text(5, 'Third', '<a:p/>'),
    );

  it('are told apart by one that is free, which the file never sees', () => {
    const { session, now, placed } = pair();
    assert.deepEqual(
      placed().map(({ shape }) => [shape.name, shape.cNvPrId]),
      [
        ['First', 7],
        ['Group 4', 4],
        ['Second', 8],
        ['Third', 5],
      ],
    );
    session.retext(PART, whole(8), [['changed']]);
    assert.ok(now().includes('<a:t>first</a:t>') && now().includes('<a:t>changed</a:t>'));
    assert.equal(now().includes('id="8"'), false);
    assert.equal(session.remove(PART, 7)?.said, 'Deleted First');
  });

  it('are as they are where no two are alike', () => {
    const [sheet] = opened(text(7, 'First', '<a:p/>')).session.document.slides;
    assert.equal(withOwnIds(sheet!), sheet);
  });

  it('are not the tree they are in, which has an id as well', () => {
    const { session, now } = opened(text(1, 'One', '<a:p/>'), text(2, 'Two', '<a:p/>'));
    assert.equal(session.remove(PART, 1)?.said, 'Deleted One');
    assert.ok(now().includes('name="Two"'));
    assert.equal(session.remove(PART, 1)?.said, null);
  });
});
