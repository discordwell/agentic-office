// The language of a file ao new made (new.ts): the starter's English until a save finds the body's words plainly of one
// other language (core/starters/language.ts), which the document then takes, so Word checks them in it. The save reads
// styles.md's last line with that language in the starter's place, and the receipt says why, and what sets another. A
// language the agent wrote there is the agent's.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { countried, languageName } from "@agentic-office/contracts/marks";
import { languageOfWords } from "@agentic-office/service/core";
import { keepNewLanguage, readNewLanguage, type Paths } from "@agentic-office/host/state";
import { languageIn, STARTER, wordsIn, type Files } from "./new-paper.ts";

const STYLES = "styles.md";
/** The language item of styles.md's last line, up to the starter's language in it. */
const ITEM = /^(File properties: .*\blanguage ")en-US(?=[",])/mu;

export interface LanguageOfSave {
  /** styles.md as the save reads it, with the language the words are in. */
  readonly over: Files;
  /** The language the document takes, and its name; null for none. */
  readonly took: { readonly tag: string; readonly name: string } | null;
  /** Whether the language stays ao's choice. */
  readonly ours: boolean;
}

/** What a save of the folder `now`, laid out as `base`, does with the language of a file ao new made; null for another. */
export function languageOfSave(p: Paths, base: Files, now: Files): LanguageOfSave | null {
  if (!readNewLanguage(p)) return null;
  const none = (ours: boolean): LanguageOfSave => ({ over: new Map(), took: null, ours });
  const is = languageIn(now);
  if (is !== languageIn(base)) return none(false);
  const spoken = is === STARTER ? languageOfWords(wordsIn(now)) : null;
  if (spoken === null || spoken === "en") return none(true);
  const tag = countried(spoken);
  const styles = (now.get(STYLES) ?? "").replace(ITEM, `$1${tag}`);
  return { over: new Map([[STYLES, styles]]), took: { tag, name: languageName(spoken) }, ours: true };
}

/** The receipt's line on the language of the file as saved and laid out again. */
export function languageSaid(p: Paths, language: LanguageOfSave | null): string[] {
  if (language === null) return [];
  if (!language.ours) keepNewLanguage(p, false);
  const { took } = language;
  if (took === null) return [];
  const laid = languageIn(new Map([[STYLES, readFileSync(join(p.folder, STYLES), "utf8")]]));
  return laid !== took.tag
    ? []
    : [
        `The document's language is ${took.tag}, as its words are ${took.name}: language "${STARTER}" on ${STYLES}'s last line makes it English.`,
      ];
}
