// What README.md says of a form's fields, each line only where the document holds one a save can fill or tick: how a
// field is filled, the format each date field takes, and what each list holds.
import type { ProjectedBlock } from "@agentic-office/contracts";
import type { FormFacts, ListForm } from "../../../core/constructs/index.ts";
import { atoms, boxes, olderForms } from "./holds.ts";

const CONTROL = '⟦control "its words"⟧';
const OLDER = '⟦field FORMTEXT: "its words"⟧';
/** How a form field is filled; an older form field shows its code. */
const fill = (field: string): string =>
  `A form field is ${field}: to fill it, write its value between the quotes, as ${field.startsWith(CONTROL) ? '⟦control "Jane Doe"⟧' : '⟦field FORMTEXT: "Jane Doe"⟧'}.`;

/** How a check box is ticked. */
export const BOX =
  "A check box is ⟦check box ☐⟧, ticked ⟦check box ☒⟧: write the other sign in it to tick or clear it.";

/** The most names and the most entries a line says. */
const NAMES = 6;
const ENTRIES = 12;

const said = (xs: readonly string[], most: number): string[] =>
  xs.length <= most ? [...xs] : [...xs.slice(0, most), `${xs.length - most} more`];
const listed = (xs: readonly string[], word: "and" | "or"): string =>
  xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} ${word} ${xs.at(-1) ?? ""}`;
const quoted = (names: readonly string[]): string[] => names.map((n) => `"${n}"`);

/** Each date field's format, the fields named where there are several. */
function dateLines({ dates }: FormFacts): string[] {
  const formats = [...new Set(dates.map((d) => d.format))];
  if (formats.length <= 1)
    return formats.map((f) => `A date field takes its date written ${f}, as the field shows it.`);
  const named = formats.map((f) => {
    const names = [...new Set(dates.filter((d) => d.format === f).map((d) => d.name))];
    return `${f} for ${said(quoted(names), NAMES).join(", ")}`;
  });
  return [`A date field takes its date written as the field shows it: ${named.join("; ")}.`];
}

/** What each list holds, the fields that share one said together. */
function listLines({ lists }: FormFacts): string[] {
  const by = new Map<string, { list: ListForm; names: Set<string> }>();
  for (const list of lists) {
    const key = JSON.stringify([list.entries, list.other]);
    const had = by.get(key) ?? { list, names: new Set() };
    had.names.add(list.name);
    by.set(key, had);
  }
  const each = [...by.values()].map(({ list, names }) => {
    const entries = said(list.entries, ENTRIES);
    const words = listed(list.other ? [...entries, "other words"] : entries, "or");
    return `${listed(said(quoted([...names]), NAMES), "and")} ${names.size === 1 ? "takes" : "take"} ${words}`;
  });
  return each.length === 0 ? [] : [`A field with a list takes an entry of it: ${each.join("; ")}.`];
}

export function fillLines(blocks: readonly ProjectedBlock[], forms?: FormFacts): string[] {
  const kinds = [
    ...(atoms(blocks, "control") > boxes(blocks) ? [CONTROL] : []),
    ...(olderForms(blocks) > 0 ? [OLDER] : []),
  ];
  return [
    ...(kinds.length === 0 ? [] : [fill(kinds.join(" or "))]),
    ...(forms === undefined ? [] : [...dateLines(forms), ...listLines(forms)]),
  ];
}
