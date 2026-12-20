// A paragraph style's own languages as a format gives them (SetParagraph.language with toStyle): each tag in the w:lang
// slot of its kind (styles/slots.ts), and a language the style carries besides the document's, in a slot its text uses,
// that the format names no more taken off, so its text follows the language above it. Written as part of the style's
// run properties (styles/style-run.ts).
import type { RefusalReason } from "@agentic-office/contracts";
import {
  langOf,
  LANGUAGE_SLOTS,
  NO_PROPS,
  otherLanguages,
  slotsOf,
  type LanguageSlot,
  type StyleSheet,
} from "../styles/index.ts";
import type { RunFace } from "../styles/style-run.ts";

export interface StyleLanguage {
  readonly edit: NonNullable<RunFace["language"]>;
  /** The note's words before and after: "lang de-DE", "no language of its own". */
  readonly said: { readonly before: string; readonly after: string };
}

const words = (tags: readonly (string | null | undefined)[]): string => {
  const named = tags.filter((t): t is string => t !== null && t !== undefined && t !== "");
  return named.length === 0 ? "no language of its own" : `lang ${named.join(", ")}`;
};

/**
 * What `language` does to style `id`'s own languages, in the slots its text uses (`slots`) and those it names; null
 * when the style has them already; the refusal when two of its tags are of one kind.
 */
export function styleLanguage(
  sheet: StyleSheet,
  id: string,
  language: string | null,
  slots: readonly LanguageSlot[],
  index: number,
): StyleLanguage | RefusalReason | null {
  const own = sheet.byId.get(id)?.rPr ?? NO_PROPS;
  const wanted = language === null ? new Map<LanguageSlot, string>() : slotsOf(language);
  if (typeof wanted === "string")
    return {
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].language`,
          problem: wanted,
          expected: "one Latin, one East Asian and one complex-script language",
          didYouMean: null,
        },
      ],
    };
  const named = new Set(wanted.values());
  const edit: { [K in LanguageSlot]?: string | null } = {};
  for (const [slot, tag] of wanted) if (langOf(own, slot) !== tag) edit[slot] = tag;
  for (const [slot, tag] of otherLanguages(own, sheet.defaults, slots))
    if (!wanted.has(slot) && !named.has(tag)) edit[slot] = null;
  if (Object.keys(edit).length === 0) return null;
  const seen = LANGUAGE_SLOTS.filter((s) => slots.includes(s) || s in edit);
  return {
    edit,
    said: {
      before: words(seen.map((s) => langOf(own, s))),
      after: words(seen.map((s) => (s in edit ? edit[s] : langOf(own, s)))),
    },
  };
}
