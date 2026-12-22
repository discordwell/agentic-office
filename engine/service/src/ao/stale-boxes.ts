// Words a save replaced (replaced-words.ts) that still stand in a text box or a block content control, whose words a
// line shows: a name changed all through the body goes out on the cover as it was, and the receipt names the line that
// holds it, and whether a save changes the words there (folder/docx/diff/box-lines.ts) or keeps them.
import type { SaveReport } from "@agentic-office/contracts/folder";
import { holds, wordsTaken } from "./replaced-words.ts";

/** An object on a line with its words in quotes (render/lines.ts). */
const WITH_WORDS =
  /⟦(text box|block content control)(?: "[^⟦⟧]*?")?: ("[^⟦⟧]*")( · kept as is)?⟧/gu;
/** The most lines one word is named on, the rest counted. */
const NAMED = 12;

interface Held {
  readonly what: string;
  readonly path: string;
  readonly line: number;
  readonly words: string;
  readonly kept: boolean;
}

function heldIn(files: ReadonlyMap<string, string>): Held[] {
  return [...files].flatMap(([path, text]) =>
    path.endsWith(".md")
      ? text.split("\n").flatMap((line, k) =>
          [...line.matchAll(WITH_WORDS)].map((m) => ({
            what: m[1] ?? "",
            path,
            line: k + 1,
            words: m[2] ?? "",
            kept: m[3] !== undefined,
          })),
        )
      : [],
  );
}

const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

/** "the text box on body.md line 1", "the text boxes on body.md lines 1 and 4 and on header-footer.md line 2". */
function placesOf(still: readonly Held[]): string {
  const kinds = [...new Set(still.map((h) => h.what))];
  const said = kinds.map((what) => {
    const those = still.filter((h) => h.what === what);
    const files = [...new Set(those.map((h) => h.path))].map((path) => {
      const lines = [...new Set(those.filter((h) => h.path === path).map((h) => String(h.line)))];
      const more = lines.length - NAMED;
      const shown = more > 0 ? [...lines.slice(0, NAMED), `${more} more`] : lines;
      return `on ${path} ${lines.length === 1 ? "line" : "lines"} ${listed(shown)}`;
    });
    return `the ${what}${those.length === 1 ? "" : what.endsWith("x") ? "es" : "s"} ${files.join(" and ")}`;
  });
  return listed(said);
}

/** A line for each word this save replaced that such an object still holds; none when none does. */
export function staleBoxes(
  base: ReadonlyMap<string, string>,
  now: ReadonlyMap<string, string>,
  report: Exclude<SaveReport, { outcome: "refused" }>,
): string[] {
  const held = heldIn(now);
  if (held.length === 0) return [];
  const taken = new Map<string, string[]>();
  for (const t of wordsTaken(base, now, report)) {
    const at = taken.get(t.words) ?? [];
    if (!at.includes(t.at)) taken.set(t.words, [...at, t.at]);
  }
  return [...taken].flatMap(([words, from]) => {
    const still = held.filter((h) => holds(h.words, words));
    const said = (those: readonly Held[], then: string): string[] =>
      those.length === 0
        ? []
        : [
            `"${words}", which this save replaced in ${listed(from)}, still stands in ${placesOf(those)}: ${then}`,
          ];
    return [
      ...said(
        still.filter((h) => !h.kept),
        "change it in the quotes there and save, unless it is to stay.",
      ),
      ...said(
        still.filter((h) => h.kept),
        "a save keeps the words there as they are, so say in your reply that they are changed in Word.",
      ),
    ];
  });
}
