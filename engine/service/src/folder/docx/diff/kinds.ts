// A line whose kind is not its block's: a fixed line changed, or a row written as text.
import type { Anchored, BaseEntry } from "./base.ts";
import { lineText } from "./line.ts";
import { readOnly, rowLineSaid, tableShape } from "./problems.ts";

/** A table's head line without its counts, which a row or column a save adds or deletes changes. */
export const counted = (raw: string): string =>
  raw.replace(/^⟦table · \d+ rows? × \d+ columns?/u, "⟦table");
const fixedKinds = new Set(["table", "opaque", "section_mark"]);

/** A body paragraph, heading or list item whose line the agent wrote as a row line. */
export const rowFromLine = (b: BaseEntry, line: Anchored): boolean =>
  line.kind === "row" && "text" in b.block && b.block.inCell === null;

/** Why a line's kind is not its block's, or null. */
export function kindProblem(b: BaseEntry, line: Anchored): ReturnType<typeof readOnly> | null {
  if (fixedKinds.has(b.block.kind)) {
    const was = b.line.kind === "fixed" ? b.line : null;
    if (line.kind === "fixed" && counted(line.raw) === counted(was?.raw ?? "")) return null;
    // Where the line shows its section's page setup in [ ], the setup changes there.
    const shown = was?.meta !== undefined;
    return readOnly(
      b.block.kind === "table"
        ? `{${b.anchor}} is a table: its ⟦table · …⟧ stays as it was, and its look, a table style's name too, goes in the [ ] before ⟦table⟧.`
        : b.block.kind !== "section_mark"
          ? `{${b.anchor}} describes an object of the document; the line stays as it was.`
          : shown
          ? `{${b.anchor}} is a section break: its ⟦section break · …⟧ stays as it was, and its section's page setup changes in the [ ] before it.`
            : `{${b.anchor}} is a section break: a save cannot change a section's page setup (orientation, size, margins, columns) yet. Keep the line as it was, and say in your reply that the page setup is not changed.`,
    );
  }
  if ((b.block.kind === "row") !== (line.kind === "row"))
    return tableShape(
      b.block.kind === "row"
        ? rowLineSaid(b.anchor, line.kind === "block" ? line.meta : [])
        : `{${b.anchor}} is not a table row.`,
    );
  return null;
}

/** The words of a table's ⟦table · …⟧ that are its look, without its counts and what it holds. */
const lookIn = (raw: string): string[] =>
  raw
    .replace(/^⟦table(?: · )?/u, "")
    .replace(/⟧$/u, "")
    .split(" · ")
    .filter((w) => w !== "" && w !== "merged cells" && !/^\d+ rows? × \d+ columns?$/u.test(w));

/**
 * The line to write in place of a refused one: its block's own line, but for a table's, whose [ ] keeps what the
 * agent wrote there and takes the look the agent wrote into ⟦table · …⟧ (a style named, a header row taken off).
 */
export function insteadOf(b: BaseEntry, line: Anchored): string {
  const was = b.line;
  if (b.block.kind !== "table" || was.kind !== "fixed") return lineText(was);
  const wrote = line.kind === "fixed" ? line : null;
  const meta = wrote?.meta ?? was.meta ?? [];
  const before = lookIn(was.raw);
  const now = wrote === null ? before : lookIn(wrote.raw);
  const off = before.includes("header row") && !now.includes("header row") ? ["no header row"] : [];
  const moved = [...off, ...now.filter((w) => !before.includes(w))].filter((w) => !meta.includes(w));
  const words = [...meta, ...moved];
  return `{${b.anchor}} ${words.length === 0 ? "" : `[${words.join(" · ")}] `}${was.raw}`;
}
