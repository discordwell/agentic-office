// styles.md's last line in ao's folder: the file's own properties and the document's language, each as its words and
// its text in quotes. A save reads the line back (diff/styles.ts); the receipt says a set_properties in the same words.
import { FILE_PROPERTIES, type FileProperty } from "../../../core/index.ts";

export type ShownProperty = FileProperty | "language";
/** What the line shows: the file's properties, then the document's language (core/styles/language.ts). */
export const SHOWN_PROPERTIES: readonly ShownProperty[] = [...FILE_PROPERTIES, "language"];

const WORDS: Readonly<Record<ShownProperty, string>> = {
  title: "title",
  author: "author",
  lastModifiedBy: "last modified by",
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
