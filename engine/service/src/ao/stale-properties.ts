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
import { holds, wordsTaken } from "./replaced-words.ts";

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
