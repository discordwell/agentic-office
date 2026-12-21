// A property of the file that still holds words a save replaced in the body, a header or a footer: a document made
// from last month's keeps last month's date in its title, which a viewer shows in its window and a PDF made from it
// as its title. The words a save took out count when they are a whole replaced stretch that names something: they hold
// a digit (a date, a year) or a capital (a name), and four letters or digits at least; never a lowercase word or a
// short number, so a typo fixed, "the" for "a" or "2" for "3" says nothing. A property holds them when it has them as
// whole words, in the same case.
import type { SaveReport } from "@agentic-office/contracts/folder";
import {
  isPropertiesLine,
  readProperties,
  WORDS,
  type ShownProperty,
} from "../folder/docx/render/properties.ts";
import { replaced } from "../folder/results/excerpts.ts";

const ANCHOR = /^\{([0-9a-z]{6})\}\+?/u;
/** Not a line's words: its anchors, look words in [ ] (not an escaped \[ or a link's words), its objects. */
const NOT_WORDS = /\{[0-9a-z]{6}\}\+?|(?<!\\)\[[^\]\n]*\](?!\()|⟦[^⟧]*⟧/gu;
/** The properties that name a work, a person or an organisation, which words of the text can be. */
const NAMING: readonly ShownProperty[] = [
  "title",
  "subject",
  "author",
  "lastModifiedBy",
  "manager",
  "company",
];

const isText = (path: string): boolean =>
  path === "body.md" || path.startsWith("body/") || path === "header-footer.md";

/** Each block's words by its anchor, its lines joined, and the line it starts on. */
function blocksOf(files: ReadonlyMap<string, string>): Map<string, { at: string; text: string }> {
  const out = new Map<string, { at: string; text: string }>();
  for (const [path, text] of files) {
    if (!isText(path)) continue;
    text.split("\n").forEach((line, k) => {
      const anchor = ANCHOR.exec(line)?.[1];
      if (anchor === undefined) return;
      const words = line.replace(NOT_WORDS, " ");
      const had = out.get(anchor);
      out.set(anchor, {
        at: had?.at ?? `${path} line ${k + 1}`,
        text: `${had?.text ?? ""} ${words}`,
      });
    });
  }
  return out;
}

/** Words that name something: a digit or a capital, and four letters or digits at least. */
const names = (words: string): boolean =>
  /[\p{N}\p{Lu}]/u.test(words) && words.replace(/[^\p{L}\p{N}]/gu, "").length >= 4;

const escaped = (s: string): string => s.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
const holds = (text: string, words: string): boolean =>
  new RegExp(`(?<![\\p{L}\\p{N}])${escaped(words)}(?![\\p{L}\\p{N}])`, "u").test(text);

/**
 * The receipt's line for each property of the file that still holds words this save replaced in a line it wrote;
 * none when none does. `base` and `now`: the folder as laid out and as saved; `report`: the save's, not refused.
 */
export function staleProperties(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
  report: Exclude<SaveReport, { outcome: "refused" }>,
): string[] {
  const styles = (now.get("styles.md") ?? "").split("\n");
  const k = styles.findIndex(isPropertiesLine);
  const props = k < 0 ? null : readProperties(styles[k] ?? "");
  if (props === null) return [];
  const written = new Set<string>(
    report.lines.flatMap((l) => (l.k === "text" ? [l.anchor] : [])),
  );
  const was = blocksOf(base);
  const taken: { readonly words: string; readonly at: string }[] = [];
  for (const [anchor, block] of blocksOf(now)) {
    const old = was.get(anchor);
    if (old === undefined || old.text === block.text || !written.has(anchor)) continue;
    for (const r of replaced(old.text, block.text))
      if (r.now !== "" && names(r.was)) taken.push({ words: r.was, at: block.at });
  }
  return NAMING.flatMap((name) => {
    const text = props[name];
    const stale = text === undefined ? [] : taken.filter((t) => holds(text, t.words));
    if (stale.length === 0) return [];
    const quoted = [...new Set(stale.map((t) => `"${t.words}", which this save replaced in ${t.at}`))];
    return [
      `The file's ${WORDS[name]} still reads "${text}", with ${quoted.join(", and ")}: to change the ${WORDS[name]} too, write its new words between its quotes on styles.md line ${k + 1}.`,
    ];
  });
}
