// styles.md's last line in ao's folder: the file's own properties and the document's languages, each as its words and
// its text in quotes. A save reads the line back (diff/styles.ts); the receipt says a set_properties in the same words.
import type { OpenDocument } from "@agentic-office/contracts";
import {
  documentLanguages,
  FILE_PROPERTIES,
  languageSlot,
  SLOT_TEXT,
  type FileProperty,
} from "../../../core/index.ts";

/**
 * The document's languages as the line shows them: the Latin text's, then the East Asian and the complex-script one,
 * each where it names a language of its kind and the document's `texts` hold such script, which it alone proofs; a
 * file from a template that names a language for a script it never uses shows only its Latin one. Undefined when
 * the styles part does not read.
 */
export function shownLanguages(doc: OpenDocument, texts: readonly string[]): string | undefined {
  const l = documentLanguages(doc);
  if (l === undefined) return undefined;
  const others = (["eastAsia", "bidi"] as const).filter(
    (s) => l[s] !== "" && languageSlot(l[s]) === s && texts.some((t) => SLOT_TEXT[s].test(t)),
  );
  return [l.val, ...others.map((s) => l[s])].filter((t) => t !== "").join(", ");
}

export type ShownProperty = FileProperty | "language";
/** What the line shows: the file's properties, then the document's language (core/styles/language.ts). */
export const SHOWN_PROPERTIES: readonly ShownProperty[] = [...FILE_PROPERTIES, "language"];

const WORDS: Readonly<Record<ShownProperty, string>> = {
  title: "title",
  subject: "subject",
  author: "author",
  lastModifiedBy: "last modified by",
  manager: "manager",
  company: "company",
  language: "language",
};
const LEAD = "File properties: ";
const NAMES = SHOWN_PROPERTIES.map((n) => WORDS[n]).join("|");
/** One item: its words and its text, which ends at the quote before the next item or the line's end. */
const ITEM = new RegExp(`(${NAMES}) "(.*?)"(?: · (?=(?:${NAMES}) ")|$)`, "gu");

export type Properties = Partial<Record<ShownProperty, string>>;

/** The line of the properties the file has a part for; null when it has none. */
export function propertiesLine(p: Properties): string | null {
  const items = SHOWN_PROPERTIES.flatMap((name) => {
    const text = p[name];
    return text === undefined ? [] : [`${WORDS[name]} "${text}"`];
  });
  return items.length === 0 ? null : `${LEAD}${items.join(" · ")}`;
}

export const isPropertiesLine = (line: string): boolean => line.startsWith(LEAD);

/** The properties a line names; null when it is not such a line as propertiesLine writes. */
export function readProperties(line: string): Properties | null {
  if (!line.startsWith(LEAD)) return null;
  const rest = line.slice(LEAD.length);
  const out: Properties = {};
  let at = 0;
  for (const m of rest.matchAll(ITEM)) {
    const name = SHOWN_PROPERTIES.find((n) => WORDS[n] === m[1]);
    if (m.index !== at || name === undefined) return null;
    out[name] = m[2] ?? "";
    at += m[0].length;
  }
  return at === rest.length ? out : null;
}
