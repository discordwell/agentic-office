// styles.md's last line in ao's folder: the file's own properties and the document's languages, each as its words and
// its text in quotes. A save reads the line back (diff/styles.ts); the receipt says a set_properties in the same words.
// After the document's language, the languages its styles and runs are marked with besides it, each with its count,
// where there are any (core/constructs/marked.ts): Word checks those words in their own language.
import type { OpenDocument } from "@agentic-office/contracts";
import { plural } from "@agentic-office/contracts/view";
import {
  languageUse,
  markedLanguages,
  shownOf,
  type MarkedLanguage,
} from "../../../core/constructs/index.ts";
import type { SetProperties } from "@agentic-office/types";
import { EDITING } from "./protection.ts";
import { FILE_PROPERTIES, type FileProperty } from "../../../core/index.ts";

/** The document's languages as the line shows them (shownOf); undefined when the styles part does not read. */
export function shownLanguages(doc: OpenDocument): string | undefined {
  const use = languageUse(doc);
  return use === undefined ? undefined : shownOf(use.defaults, use.slots);
}

/** The languages marked besides the document's as the line says them: "de-DE (2 styles), fr-FR (1 style, 7 runs)". */
export const markedText = (marked: readonly MarkedLanguage[]): string =>
  marked
    .map((m) => {
      const counts = [
        ...(m.styles > 0 ? [plural(m.styles, "style")] : []),
        ...(m.runs > 0 ? [plural(m.runs, "run")] : []),
      ];
      return `${m.tag} (${counts.join(", ")})`;
    })
    .join(", ");

/** The other languages' text for the line; undefined when every style and run follows the document's. */
export function shownMarks(doc: OpenDocument): string | undefined {
  const marked = markedLanguages(doc);
  return marked.length === 0 ? undefined : markedText(marked);
}

export type ShownProperty = FileProperty | "language" | "marked" | "editing";
/**
 * What the line shows: the file's properties, the document's language (core/styles/language.ts), the others its styles
 * and runs are marked with, and, of a protected file or a form, what Word's Restrict Editing leaves a person
 * (protection.ts), which a save takes on the line of any other file too.
 */
export const SHOWN_PROPERTIES: readonly ShownProperty[] = [
  ...FILE_PROPERTIES,
  "language",
  "marked",
  "editing",
];

/** Each item's words on the line. */
export const WORDS: Readonly<Record<ShownProperty, string>> = {
  title: "title",
  subject: "subject",
  author: "author",
  lastModifiedBy: "last modified by",
  manager: "manager",
  company: "company",
  keywords: "keywords",
  description: "description",
  category: "category",
  language: "language",
  marked: "also marked",
  editing: "restrict editing",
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

const BESIDE = /^(?:[-*•·]\s+)?(.*?)[\s.;]*$/su;

/**
 * styles.md with the items typed on a line of their own, under or over the properties line, on that line, and their own
 * line left empty, so every other keeps its number: a person adds a line at the end of a file, not words to its last.
 */
export function itemsOnLine(text: string): string {
  const lines = text.split("\n");
  const k = lines.findIndex(isPropertiesLine);
  const shown = k < 0 ? null : readProperties(lines[k] ?? "");
  if (shown === null) return text;
  let all = shown;
  const rest = lines.map((l, i) => {
    const own = i === k ? "" : (BESIDE.exec(l)?.[1] ?? "");
    const items = own === "" ? null : readProperties(isPropertiesLine(own) ? own : `${LEAD}${own}`);
    if (items === null) return l;
    all = { ...all, ...items };
    return "";
  });
  if (all === shown) return text;
  rest[k] = propertiesLine(all) ?? "";
  return rest.join("\n");
}

/** A set_properties as a receipt's change line says it: the items it set, then each language it took off. */
export function propertiesWords(op: SetProperties): string {
  const places = new Map<string, string[]>();
  for (const m of op.unmark ?? []) places.set(m.language, [...(places.get(m.language) ?? []), m.from]);
  const off = [...places].map(([tag, from]) => `${tag} taken off the ${from.join(" and ")}`);
  const { editing, unmark: _unmark, op: _op, ...texts } = op;
  const line = propertiesLine(editing === undefined ? texts : { ...texts, editing: EDITING[editing] });
  if (off.length === 0) return line ?? op.op;
  return `${line ?? LEAD.trimEnd()}${line === null ? " " : " · "}${off.join(" · ")}`;
}
