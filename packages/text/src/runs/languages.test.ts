/** The languages PowerPoint treats apart, from the bodies T15 tagged in them. */

import { describe, expect, it } from 'vitest';

import spacing from '../../../../corpus/ground-truth/line-spacing.json' with { type: 'json' };

import { holdsMarks, isThai, spreadsCharacters, type RunLanguages } from './languages.js';

interface SetBody {
  readonly id: string;
  readonly xml: string;
  /** Text, where its first character starts, its baseline, and where its last one starts. */
  readonly drawn: readonly (readonly [text: string, along: number, across: number, last: number])[];
}

const bodies = spacing.bodies as unknown as readonly SetBody[];

/** What the first run of a body states. */
function languagesOf({ xml }: SetBody): RunLanguages {
  const attrs = /<a:rPr([^>]*)>/.exec(xml)?.[1] ?? '';
  const stated = (name: string): string | undefined =>
    new RegExp(` ${name}="([^"]*)"`).exec(attrs)?.[1];
  return { lang: stated('lang'), altLang: stated('altLang') };
}

describe('the languages of a run', () => {
  /** One justified line of Japanese, five characters and a full stop, in one language or another. */
  const LINE = '日本語日本。日本語日';
  const tagged = bodies.filter(
    ({ id, xml }) => /^tagged-(?!inherits)/.test(id) && xml.includes(`<a:t>${LINE}</a:t>`),
  );

  it('are the ones PowerPoint hung the full stop of', () => {
    expect(tagged).toHaveLength(13);
    const hung = tagged.filter(({ drawn }) => drawn[1]?.[2] === drawn[0]?.[2]);
    expect(hung).toHaveLength(8);
    expect(tagged.filter((body) => holdsMarks(languagesOf(body)))).toEqual(hung);
  });

  it('are the ones PowerPoint parted the characters of', () => {
    const natural = 4 * 20;
    const parted = tagged.filter(({ drawn }) => (drawn[0]?.[3] ?? 0) > natural + 1);
    expect(parted).toHaveLength(6);
    expect(tagged.filter((body) => spreadsCharacters(languagesOf(body)))).toEqual(parted);
  });

  it('are Thai by either tag', () => {
    const thai = bodies.filter(({ id }) => /^shaped-(thaiDist-thai(-alt)?|dist-thai-en)$/.test(id));
    expect(thai.map((body) => isThai(languagesOf(body)))).toEqual([false, true, true]);
    // The two PowerPoint parted are the two that say Thai.
    const [, ...two] = thai;
    for (const { drawn } of two) expect(drawn[0]?.[1]).toBe(0);
  });

  it('are named in either case, and by the whole of a first subtag', () => {
    expect(holdsMarks({ lang: 'JA-jp' })).toBe(true);
    expect(holdsMarks({ altLang: 'ZH-Hant-TW' })).toBe(true);
    expect(spreadsCharacters({ lang: 'KO' })).toBe(true);
    expect(isThai({ altLang: 'TH' })).toBe(true);
    // Javanese, Zhuang and Konkani.
    expect(holdsMarks({ lang: 'jav-ID', altLang: 'zha' })).toBe(false);
    expect(spreadsCharacters({ lang: 'kok-IN' })).toBe(false);
  });

  it('are none where nothing is stated', () => {
    expect([holdsMarks({}), spreadsCharacters({}), isThai({})]).toEqual([false, false, false]);
  });
});
