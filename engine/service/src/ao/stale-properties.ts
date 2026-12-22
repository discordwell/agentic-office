// A property of the file that still holds words a save replaced in the body, a header or a footer (replaced-words.ts):
// a document made from last month's keeps last month's date in its title, which a viewer shows in its window and a PDF
// made from it as its title.
import type { SaveReport } from "@agentic-office/contracts/folder";
import {
  isPropertiesLine,
  readProperties,
  WORDS,
  type ShownProperty,
} from "../folder/docx/render/properties.ts";
import { holds, wordsTaken, type Taken } from "./replaced-words.ts";

/** The properties that name a work, a person or an organisation, which words of the text can be. */
const NAMING: readonly ShownProperty[] = [
  "title",
  "subject",
  "author",
  "lastModifiedBy",
  "manager",
  "company",
];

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
  const taken = wordsTaken(base, now, report);
  const stale = NAMING.flatMap((name) => {
    const text = props[name];
    const words = text === undefined ? [] : replacedIn(text, taken);
    return text === undefined || words.length === 0 ? [] : [{ name: WORDS[name], text, words }];
  });
  return [...new Set(stale.map((s) => s.text))].map((text) => {
    const same = stale.filter((s) => s.text === text);
    const names = same.map((s) => s.name).join(" and ");
    const quoted = (same[0]?.words ?? []).join(", and ");
    return `The file's ${names} still ${same.length === 1 ? "reads" : "read"} "${text}", with ${quoted}: to change the ${names} too, write ${same.length === 1 ? "its" : "their"} new words between ${same.length === 1 ? "its" : "their"} quotes on styles.md line ${k + 1}.`;
  });
}

/** The replaced words the text holds, none that stand in longer ones of them, each with the first place and a count. */
function replacedIn(text: string, taken: readonly Taken[]): string[] {
  const held = [...new Set(taken.map((t) => t.words))].filter((w) => holds(text, w));
  return held
    .filter((w) => !held.some((o) => o !== w && holds(o, w)))
    .map((w) => {
      const [first, ...more] = [...new Set(taken.flatMap((t) => (t.words === w ? [t.at] : [])))];
      const others = more.length === 0 ? "" : ` and ${more.length} more ${more.length === 1 ? "place" : "places"}`;
      return `"${w}", which this save replaced in ${first ?? ""}${others}`;
    });
}
