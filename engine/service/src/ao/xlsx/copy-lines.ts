// book.md's lines that make a sheet a copy of another: `May · copy of April` holds all that April holds, and
// `May · copy of April, figures empty` the same without its typed numbers. The copies are made before the save reads
// the rest (cli copies-first.ts), so a line of the copy's own file, or of its sections of format.md and charts.md,
// changes the copy. A line whose copy cannot be made is refused (copyWhy), and its sheet waits.
import { pageChanges } from "../../core/printing/index.ts";
import { NO_PRINT, type WorkbookModel } from "../../core/sml/index.ts";
import { from, linesOf, type Line } from "./book-lines.ts";
import { bookLine, OPENS, type SheetLine } from "./book.ts";
import { item, type Call } from "./calls.ts";
import type { SheetEdit } from "./edits.ts";
import { nameFaults } from "./sheet-names.ts";

export type CopyEdit = Extract<SheetEdit, { kind: "tab" }> & {
  readonly like: { readonly of: string; readonly empty: boolean };
};
export const isCopy = (e: SheetEdit): e is CopyEdit => e.kind === "tab" && e.like !== undefined;

const fold = (name: string): string => name.toLowerCase();
const named = (base: readonly SheetLine[], name: string): SheetLine | undefined =>
  base.find((b) => fold(b.name) === fold(name));

/** The sheet a line stands for: the one of its name, or the one of its number that no line names, given a new name. */
function sheetOf(base: readonly SheetLine[], read: readonly Line[], l: Line | undefined): SheetLine | undefined {
  if (l === undefined || l.copy !== null) return undefined;
  const own = base.find((b) => b.n === l.n);
  return named(base, l.name) ?? (read.some((x) => x.name === own?.name) ? undefined : own);
}

/** The sheet a copy's line names: by its name, or by the new name another line gives it by its number. */
const sourceOf = (base: readonly SheetLine[], read: readonly Line[], of: string): SheetLine | undefined =>
  named(base, of) ?? sheetOf(base, read, read.find((l) => l.copy === null && fold(l.name) === fold(of)));

/**
 * The copies the lines ask for that the book as laid out can make: of a sheet it holds, under a name a sheet can take.
 * Each goes after the sheet of the nearest line above it that the book holds; the last line first, so that copies one
 * under another stand in the lines' order.
 */
export function copiesAsked(base: readonly SheetLine[], text: string): CopyEdit[] {
  const read = linesOf(text, [], []);
  const faults = new Set(nameFaults(base, read).map((f) => f.line));
  const out: CopyEdit[] = [];
  for (const [k, l] of read.entries()) {
    const source = l.copy === null ? undefined : sourceOf(base, read, l.copy.of);
    if (l.copy === null || source === undefined || faults.has(l) || named(base, l.name) !== undefined)
      continue;
    const above = read.slice(0, k).flatMap((x) => sheetOf(base, read, x) ?? []);
    out.unshift({
      kind: "tab",
      item: { add: l.name, after: above.at(-1)?.name ?? "" },
      like: { of: source.name, empty: l.copy.empty },
      from: from(l, null),
    });
  }
  return out;
}

/** Why each copy's line left once the copies are made stands for none. */
export function copyFaults(base: readonly SheetLine[], read: readonly Line[]): { line: Line; why: string }[] {
  const names = nameFaults(base, read);
  return read.flatMap((line) => {
    if (line.copy === null) return [];
    const { of } = line.copy;
    const has = named(base, line.name);
    const why =
      has !== undefined
        ? `the book holds a sheet ${has.name} already, and a copy is a new sheet: give the copy's line a name no sheet has`
        : (names.find((f) => f.line === line)?.why ??
          (sourceOf(base, read, of) === undefined
            ? `the book holds no sheet ${of} to copy: it holds ${base.map((b) => b.name).join(", ")}`
            : `${of} was not copied`));
    return [{ line, why }];
  });
}

/** The copies as one call, in the core's terms. */
export function copyCall(model: WorkbookModel, copies: readonly CopyEdit[]): Call[] {
  const key = (name: string | undefined) => model.sheets.find((s) => s.name === name)?.key ?? null;
  const items = copies.flatMap((e) => {
    const sheet = key(e.like.of);
    const op = { op: "add_sheet", name: e.item.add ?? "", after: key(e.item.after) } as const;
    return sheet === null
      ? []
      : [{ ...item(e, "ops", {}), op: { ...op, like: { sheet, empty: e.like.empty } } }];
  });
  return items.length === 0 ? [] : [{ tool: "batch", sheet: null, items }];
}

/** The copy's line as laid out with the words the agent's line gives over it. */
function lookOver(laid: SheetLine, l: Line): SheetLine {
  const own = l.look;
  const page = pageChanges(NO_PRINT.page, own.page);
  // A sheet prints at a scale or fitted to pages, so words of the one take the other off.
  const fits = own.fitWidth || own.page.wide !== null || own.page.tall !== null;
  const scaled = own.page.scale !== null;
  return {
    ...laid,
    hidden: own.hidden,
    opens: own.opens,
    frozen: own.frozen ?? laid.frozen,
    titleRows: own.titleRows ?? laid.titleRows,
    titleCols: own.titleCols ?? laid.titleCols,
    fitWidth: own.fitWidth || (laid.fitWidth && !scaled && own.page.wide === null),
    landscape: / · portrait\b/u.test(l.text) ? false : own.landscape || laid.landscape,
    page: {
      ...laid.page,
      ...(fits ? { scale: null } : {}),
      ...(own.fitWidth ? { wide: null } : {}),
      ...(scaled ? { wide: null, tall: null } : {}),
      ...page,
    },
  };
}

/**
 * book.md once the copies `made` are: each one's line as the book laid out again (`after`) gives it, with the line's
 * own words of how it shows and prints set over it, and every other line under the number its sheet has now. A number
 * no sheet of `before` had is dropped, as a sheet made since may have it.
 */
export function bookCopied(
  text: string,
  before: readonly SheetLine[],
  after: readonly SheetLine[],
  made: ReadonlySet<string>,
): string {
  const lines = text.split("\n");
  for (const l of linesOf(text, [], [])) {
    const laid = after.find((s) => s.name === l.name);
    const k = l.line - 1;
    if (made.has(l.name) && l.copy !== null && laid !== undefined) {
      lines[k] = bookLine(lookOver(laid, l));
      continue;
    }
    const was = before.find((s) => s.n === l.n);
    const now = after.find((s) => s.name === was?.name);
    // A book of one sheet does not say that it opens on it; one of two sheets does (bookText).
    const opens = before.length === 1 && now?.opens === true && !l.look.opens ? ` · ${OPENS}` : "";
    lines[k] = `${now === undefined ? "" : `${now.n}. `}${l.text.replace(/^\d+\.\s+/u, "")}${opens}`;
  }
  return lines.join("\n");
}
