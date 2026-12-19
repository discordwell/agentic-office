// A sheet a book.md line would add, the line refused for a word no sheet line takes, is not made in the save: the
// sheet's own file and every cell or range line whose formula reads it wait for that line. Each is named with the
// book.md line to fix and kept for the next save, not sent to be refused as reading a sheet the book lacks.
import { tokenizeFormula } from "../../core/formula/index.ts";
import type { Problem, SheetEdit } from "./edits.ts";

/** A sheet a refused book.md line would add, and that line's number in book.md. */
export interface Waiting {
  readonly name: string;
  readonly line: number;
}

/** Whether a formula, with or without its "=", reads a cell of sheet `name`, by any case. */
export function formulaReads(formula: string, name: string): boolean {
  const t = tokenizeFormula(formula.replace(/^=/u, ""));
  const n = name.toLowerCase();
  return (
    t.ok &&
    t.tokens.list.some(
      (k) =>
        k.kind === "ref" &&
        k.prefix !== null &&
        (k.prefix.first?.toLowerCase() === n || k.prefix.last?.toLowerCase() === n),
    )
  );
}

const formulaOf = (e: SheetEdit): string | null =>
  e.kind === "fill"
    ? e.formula
    : e.kind === "set" && typeof e.value === "string" && e.value.startsWith("=")
      ? e.value
      : null;

const why = (w: Waiting): string =>
  `waits for book.md line ${String(w.line)}, which adds the sheet ${w.name} and is not written: ` +
  "fix that line, then save again";

/**
 * The edits less those on a waiting sheet or whose formula reads one; each of those adds its problem to `problems`,
 * a sheet's own file once.
 */
export function waitingEdits(
  edits: readonly SheetEdit[],
  waits: readonly Waiting[],
  problems: Problem[],
): SheetEdit[] {
  if (waits.length === 0) return [...edits];
  const own = new Set<string>();
  return edits.filter((e) => {
    const on = e.kind === "tab" ? undefined : waits.find((w) => w.name === e.sheet);
    if (on !== undefined) {
      if (!own.has(on.name))
        problems.push({ file: `sheets/${on.name}.md`, line: null, text: on.name, why: why(on) });
      own.add(on.name);
      return false;
    }
    const f = formulaOf(e);
    const read = f === null ? undefined : waits.find((w) => formulaReads(f, w.name));
    if (read === undefined || e.kind === "tab") return true;
    const at = e.kind === "fill" ? e.range : e.kind === "set" ? e.at : "";
    const line = e.from.lines[0] ?? null;
    problems.push({ file: e.from.file, line, text: `${at}: ${f ?? ""}`, why: why(read) });
    return false;
  });
}
