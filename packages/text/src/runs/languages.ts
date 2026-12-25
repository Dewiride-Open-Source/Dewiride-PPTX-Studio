/** What PowerPoint reads out of the language a run is tagged with. Experiment T15, ADR 0067. */

/** `a:rPr/@lang` and `@altLang`, each inherited on its own where a run leaves it out. */
export interface RunLanguages {
  readonly lang?: string | undefined;
  readonly altLang?: string | undefined;
}

/** Whether a tag names one of these languages, in either case (RFC 5646, 2.1.1). */
const names = (languages: RegExp, tag: string | undefined): boolean =>
  tag !== undefined && languages.test(tag);

/**
 * Whether a run's marks are held to their line: kept from starting or ending one, or hung past it.
 *
 * Only in Japanese and Chinese, by either tag; Korean, English and untagged text hold none.
 */
export function holdsMarks({ lang, altLang }: RunLanguages): boolean {
  const held = /^(ja|zh)\b/i;
  return names(held, lang) || names(held, altLang);
}

/** Whether `just` parts a run's characters as it parts words: by the first tag alone. */
export function spreadsCharacters({ lang }: RunLanguages): boolean {
  return names(/^(ja|zh|ko)\b/i, lang);
}

/** Whether a run is tagged Thai, by either tag, which lets `thaiDist` part its letters. */
export function isThai({ lang, altLang }: RunLanguages): boolean {
  const thai = /^th\b/i;
  return names(thai, lang) || names(thai, altLang);
}
