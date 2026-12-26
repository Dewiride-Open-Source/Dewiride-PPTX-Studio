/** What a key means to the slide. */

/** The way each arrow key goes, right and down. */
export const ARROWS: Partial<Record<string, readonly [number, number]>> = {
  ArrowLeft: [-1, 0],
  ArrowRight: [1, 0],
  ArrowUp: [0, -1],
  ArrowDown: [0, 1],
};

/**
 * Whether a key asks for the last step back or on: by the letter it types, and by where it is on a
 * keyboard that types no Latin one there.
 */
export function historyOf(
  event: Pick<KeyboardEvent, 'key' | 'code' | 'shiftKey'> & KeyPress,
): 'undo' | 'redo' | null {
  const { key, code, altKey, ctrlKey, metaKey, shiftKey } = event;
  if (!(ctrlKey || metaKey) || altKey || event.getModifierState('AltGraph')) return null;
  const letter = (/^[a-z]$/i.test(key) ? key : code.replace(/^Key/, '')).toLowerCase();
  if (letter === 'z') return shiftKey ? 'redo' : 'undo';
  return letter === 'y' ? 'redo' : null;
}

/** Of a `KeyboardEvent`, what says which character it types. */
export type KeyPress = Pick<
  KeyboardEvent,
  'key' | 'altKey' | 'ctrlKey' | 'metaKey' | 'getModifierState'
>;

/**
 * The character a key types on a `navigator.platform`, or nothing. AltGr goes by a name of its own, and
 * Option on a Mac types as Shift does, where Alt elsewhere asks for a menu.
 */
export function characterOf(event: KeyPress, platform: string): string | null {
  const { key, altKey, ctrlKey, metaKey } = event;
  if ([...key].length !== 1) return null;
  if (event.getModifierState('AltGraph')) return key;
  const asksForMenu = altKey && !/^(?:Mac|iP)/.test(platform);
  return ctrlKey || metaKey || asksForMenu ? null : key;
}
