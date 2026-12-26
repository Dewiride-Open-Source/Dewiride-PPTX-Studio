import assert from 'node:assert/strict';
import { describe, it } from 'node:test';

import { ARROWS, characterOf } from './keys.ts';

type Modifier = 'Control' | 'Alt' | 'Meta' | 'AltGraph';

/** The character of a key pressed with some modifiers down, on Windows unless said otherwise. */
const typed = (key: string, down: readonly Modifier[] = [], platform = 'Win32'): string | null =>
  characterOf(
    {
      key,
      ctrlKey: down.includes('Control'),
      altKey: down.includes('Alt'),
      metaKey: down.includes('Meta'),
      getModifierState: (name) => down.some((one) => one === name),
    },
    platform,
  );

describe('the character of a key', () => {
  it('is the key itself, whole, where it is one character', () => {
    for (const key of ['a', 'A', ' ', 'é', 'ж', '日', '\u{1F600}']) assert.equal(typed(key), key);
  });

  it('is nothing for a key that has a name', () => {
    for (const key of ['Enter', 'Tab', 'F2', 'ArrowLeft', 'Dead', 'Process', 'Shift'])
      assert.equal(typed(key), null);
  });

  it('is nothing for a shortcut', () => {
    for (const modifier of ['Control', 'Alt', 'Meta'] as const) {
      for (const key of ['a', 'ж', '/']) assert.equal(typed(key, [modifier]), null, modifier);
    }
    assert.equal(typed('c', ['Meta'], 'MacIntel'), null);
    assert.equal(typed('c', ['Control', 'Alt'], 'MacIntel'), null);
  });

  it('is what AltGr makes, whether or not that is given as Ctrl and Alt as well', () => {
    assert.equal(typed('ł', ['AltGraph']), 'ł');
    assert.equal(typed('@', ['AltGraph', 'Control', 'Alt']), '@');
  });

  it('is what Option makes on a Mac and on an iPad', () => {
    for (const platform of ['MacIntel', 'iPad', 'iPhone']) {
      assert.equal(typed('ø', ['Alt'], platform), 'ø');
      assert.equal(typed('@', ['Alt'], platform), '@');
    }
  });
});

describe('the arrow keys', () => {
  it('go one way each, down being more', () => {
    assert.deepEqual(ARROWS, {
      ArrowLeft: [-1, 0],
      ArrowRight: [1, 0],
      ArrowUp: [0, -1],
      ArrowDown: [0, 1],
    });
  });
});
