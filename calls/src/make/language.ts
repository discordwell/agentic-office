// The language that a new file is asked for in.
import type { Refused } from "../types.ts";

/** Whether a tag begins with a language's own two or three letters, as "de-AT" does and "German" does not. */
function isLanguage(tag: string): boolean {
  try {
    return /^[a-z]{2,3}(?:-|$)/iu.test(tag) && Intl.getCanonicalLocales(tag).length === 1;
  } catch {
    return false;
  }
}

/** Why a language is none; null for one, or where none is given. */
export const languageFault = (language: string | undefined): Refused | null =>
  language === undefined || isLanguage(language) ? null : { ok: false, refused: [{ edit: null, code: "no_language", said: `"${language}" is no language: write it as "en-GB" or "de".` }] };
