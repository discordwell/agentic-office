// A sheet file's `#` lines that are no fact of the workbook: the layout's own, and those a writer put there. A new
// sheet's file often starts with one, `# Kiln costs`: where no line of the file writes in row 1, it is the sheet's
// title and is written in A1; where one does, the title stands in the cells already, and the save says nothing of it.
import { factRefusal } from "./facts.ts";
import { ownFact } from "./layout-lines.ts";
import type { Parsed } from "./parse.ts";
import type { SheetLayout } from "./sheet.ts";

/** The `#` lines the layout of a sheet holds. */
export const headsOf = (base: SheetLayout): ReadonlySet<string> =>
  new Set(base.text.split("\n").filter((l) => l.startsWith("#")));

/** The longest line read as a title. */
const TITLE = 80;
/** A name a workbook gives a sheet of its own accord, which is no title. */
const DEFAULT_NAME = /^\p{L}+\s?\d+$/u;

const wordsOf = (line: string): string => line.replace(/^#+\s*/u, "").trim();

/** Whether words read as a title: short, of one sentence with no full stop, and no formula. */
const isTitle = (t: string): boolean =>
  t.length <= TITLE && /\p{L}/u.test(t) && !/[.!?;](?:\s|$)|^[=+@'-]/u.test(t);

/** Whether a line writes in row 1, or moves rows and columns, so that A1 is not the file's to give. */
function claimsTop(p: Parsed): boolean {
  if (p.kind === "structure" || p.kind === "new_row") return true;
  if (p.kind === "range") return p.area.top === 1;
  return (p.kind === "cell" || p.kind === "row" || p.kind === "note") && p.row === 1;
}

/**
 * The lines of a new sheet's file with a title written as a `#` line at its head read as cell A1, or with the
 * writer's `#` lines there left out where another line writes in row 1 or the title is the name a new sheet has
 * anyway; any other sheet's lines as they are.
 */
export function headRead(parsed: readonly Parsed[], base: SheetLayout, sheet: string): Parsed[] {
  const end = parsed.findIndex((p) => p.kind !== "fact" && p.kind !== "blank");
  const heads = headsOf(base);
  const mine = parsed
    .slice(0, Math.max(end, 0))
    .filter((p) => p.kind === "fact" && !ownFact(p.text, heads) && factRefusal(p.text) === null);
  const [first] = mine;
  if (base.entries.size > 0 || first?.kind !== "fact") return [...parsed];
  const title = wordsOf(first.text);
  const name = title === sheet && DEFAULT_NAME.test(title);
  if (name || parsed.some(claimsTop)) return parsed.filter((p) => !mine.includes(p));
  if (!isTitle(title)) return [...parsed];
  const { line } = first;
  return parsed.map((p) =>
    p === first ? { kind: "cell", line, key: "A1", row: 1, col: 1, text: title } : p,
  );
}
