// Removed means gone: when a save deletes a sheet or a slide, the receipt names each of its words the saved file still
// holds in any part (shared strings, names, comments, caches, links, document properties), or says it holds none, so
// a reply that says private text is gone rests on a check of the file.
import { readFileSync } from "node:fs";
import {
  DEFAULT_LIMITS,
  escapeText,
  openPackage,
  packageParts,
  partXml,
} from "@agentic-office/service/core";

/** A text under this many characters, or with no letter, is too common to name. */
const LEAST = 4;
/** Texts named one by one; past this many the rest are counted. */
const NAMED = 6;

/** The texts worth looking for: each once, with a letter, of LEAST characters or more, and not in `kept`. */
export function telling(texts: Iterable<string>, kept: ReadonlySet<string>): string[] {
  const out = new Set<string>();
  for (const raw of texts) {
    const t = raw.trim();
    if (t.length >= LEAST && /\p{L}/u.test(t) && !kept.has(t)) out.add(t);
  }
  return [...out];
}

/**
 * A part's words as a leftover is looked for in them: values, each a cell's or a chart point's whole text, which hold
 * a leftover only as all of it, since a kept cell's own words may hold a deleted one's; and free text, a formula's,
 * a note's, a name's or a property's, which holds one anywhere in it.
 */
interface PartWords {
  readonly name: string;
  readonly values: ReadonlySet<string>;
  readonly free: string;
}

const contents = (xml: string, tag: RegExp): string[] =>
  [...xml.matchAll(tag)].map((m) => m[1] ?? "");
const T = /<t(?:\s[^>]*)?>([^<]*)<\/t>/gu;

/** `xml` without each element's text that is, whole, one of `shown`. */
const unshown = (xml: string, shown: readonly string[]): string =>
  shown.reduce((x, s) => x.replaceAll(`>${escapeText(s)}<`, "><"), xml);

function wordsOf(name: string, xml: string, shown: readonly string[]): PartWords {
  if (name === "/xl/sharedStrings.xml") {
    const items = contents(xml, /<si>(.*?)<\/si>/gsu).map((si) => contents(si, T).join(""));
    return { name, values: new Set(items), free: "" };
  }
  if (/^\/xl\/worksheets\/[^/]+\.xml$/u.test(name)) {
    const values = [...contents(xml, T), ...contents(xml, /<v>([^<]*)<\/v>/gu)];
    const formulas = contents(xml, /<f(?:\s[^>]*)?>([^<]*)<\/f>/gu);
    return { name, values: new Set(values), free: formulas.join("\n") };
  }
  if (/^\/xl\/charts\/[^/]+\.xml$/u.test(name)) {
    const v = /<c:v>([^<]*)<\/c:v>/gu;
    return { name, values: new Set(contents(xml, v)), free: xml.replace(v, "") };
  }
  return { name, values: new Set(), free: unshown(xml, shown) };
}

const holds = (p: PartWords, t: string): boolean =>
  [escapeText(t), t].some((w) => p.values.has(w) || p.free.includes(w));

/** What of a saved file is no leftover: the parts whose words it shows, and the texts it shows in other parts. */
export interface Shown {
  readonly parts: ReadonlySet<string>;
  readonly texts: readonly string[];
}
const NOTHING: Shown = { parts: new Set(), texts: [] };

/** Each of `texts` a part of the saved package `file` holds outside what it shows, as `"text" in part`. */
function heldIn(file: string, texts: readonly string[], shown: Shown): string[] {
  if (texts.length === 0) return [];
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, [
    "spreadsheet",
    "presentation",
  ]);
  if (!o.ok) return [];
  const parts = packageParts(o.doc).flatMap((p) => {
    if (shown.parts.has(p.name)) return [];
    const x = partXml(o.doc, p.name);
    return x?.ok === true ? [wordsOf(p.name, x.xml.text, shown.texts)] : [];
  });
  return texts.flatMap((t) => {
    const at = parts.find((p) => holds(p, t));
    return at === undefined ? [] : [`"${t}" in ${at.name}`];
  });
}

/**
 * The receipt's line on what the save deleted (`what`: "the deleted sheet Costs") still in the saved file, outside
 * what the file shows (`shown`).
 */
export function goneLine(
  what: string,
  file: string,
  texts: readonly string[],
  shown: Shown = NOTHING,
): string {
  const held = heldIn(file, texts, shown);
  const named =
    held.length <= NAMED
      ? held.join("; ")
      : `${held.slice(0, NAMED).join("; ")} and ${held.length - NAMED} more`;
  return held.length === 0
    ? `Text of ${what} still in the saved file: none, in any part.`
    : `Text of ${what} still in the saved file, to remove: ${named}.`;
}
