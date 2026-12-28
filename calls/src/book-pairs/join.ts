// join for workbooks: what somebody made of a file, put onto another version of it.
import { savePackage, unreadPart } from "@agentic-office/service/core";
import { joinBooks as joined, type JoinClash, type LeftOut, type Spot } from "@agentic-office/service/core/book-join";
import { diffBooks, thingsOf } from "@agentic-office/service/core/book-pairs";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { macroNotes, signatureNotes } from "../kept.ts";
import type { JoinOptions, Note, Refused, Versions } from "../types.ts";
import { changesOf, movedOf, toldOf } from "./changes.ts";
import { notesOf } from "./compare.ts";
import { bookReady } from "../book/open.ts";
import { calculator } from "../book/calculator.ts";
import { addressOf, cellLine, colsText, orderLine, rowLine, rowsText } from "./lines.ts";
import type { BookChange, BookClash, BookJoined } from "../book/types.ts";
import { cellKey } from "@agentic-office/service/ao/xlsx";

/** The most the formulas may take that read changes of both sides. */
const DEADLINE_MS = 10_000;

/** A cell's, a row's or a column's address in a file, "Hires!B7"; a sheet's is its name. */
function addressAt(m: WorkbookModel, at: Spot): { readonly line: string; readonly sheet: string; readonly cells: string | null } | null {
  const s = m.sheets.find((x) => x.key === at.sheet);
  if (s === undefined) return null;
  const cells = at.row > 0 && at.col > 0 ? cellKey(at.row, at.col) : at.row > 0 ? rowsText(at.row, at.row) : at.col > 0 ? colsText(at.col, at.col) : null;
  return { line: cells === null ? s.name : addressOf(s, cells), sheet: s.name, cells };
}

function textAt(m: WorkbookModel, at: Spot | null, of: JoinClash["of"]): string | null {
  const s = m.sheets.find((x) => x.key === at?.sheet);
  if (s === undefined || at === null) return null;
  if (of === "sheet") return s.name;
  if (of === "order") return orderLine(s, at.row, s.used?.bottom ?? at.row);
  if (of === "row") return rowLine(m, s, at.row);
  if (of === "column") return `columns ${colsText(at.col, at.col)}`;
  const c = s.cells.get(at.row, at.col);
  return c === undefined ? null : cellLine(m, c);
}

const WHY: Readonly<Record<string, string>> = {
  kept_cell: "it belongs to an array, a data table or a PivotTable, which no single cell of is written",
  formula_unread: "its formula is one that ao does not write",
  kept_part_refers: "something in the file that ao does not rewrite, as a PivotTable, stands on these cells",
};

function leftOut(theirs: WorkbookModel, l: LeftOut, change: BookChange | undefined): Note {
  const at = l.at === null ? null : addressAt(theirs, l.at);
  const code = typeof l.why === "string" ? l.why : l.why.code;
  const line = change?.line ?? at?.line ?? null;
  return { code: "not_brought", line, said: `${line ?? "A change"} did not come over: ${WHY[code] ?? `the file does not take it (${code})`}. \`differs\` has it.` };
}

export async function joinWorkbooks({ base, theirs, now }: Versions, { prefer = "now", only, date = new Date() }: JoinOptions): Promise<BookJoined | Refused> {
  const files = [await bookReady(base), await bookReady(theirs), await bookReady(now)];
  const [b, t, n] = files.flatMap((f) => (f.ok ? [f.book] : []));
  if (b === undefined || t === undefined || n === undefined) return { ok: false, refused: files.flatMap((f) => (f.ok ? [] : [f.refused])).slice(0, 1) };
  const told = toldOf(diffBooks(b.model, t.model));
  const byItem = new Map(told.map((x) => [x.item, x.change]));
  const unknown = only?.find((id) => !told.some((x) => x.change.id === id));
  if (unknown !== undefined)
    return { ok: false, refused: [{ edit: null, code: "no_such_change", said: `No change between \`base\` and \`theirs\` has the id "${unknown}": take the ids from \`compare(base, theirs)\`.` }] };
  const wanted = only === undefined ? null : new Set(told.filter((x) => only.includes(x.change.id)).map((x) => x.item));
  const made = await joined({
    base: b,
    theirs: t,
    now: n,
    prefer,
    wants: (item) => wanted === null || wanted.has(item),
    reckoning: { calculator: calculator(), deadlineMs: DEADLINE_MS, today: date.toISOString().slice(0, 10) },
  });
  const file = made.book.doc === n.doc ? now : savePackage(made.book.doc);
  if (file !== now) {
    const unread = unreadPart(now, file);
    if (unread !== null) throw new Error(`the join would leave ${unread.part} so that no program opens it whole (${unread.detail})`);
  }
  const { model } = made.book;
  const d = diffBooks(n.model, model);
  const [changes, moved] = [changesOf(d), movedOf(d)];
  return {
    ok: true,
    format: "workbook",
    file,
    changes,
    moved,
    clashes: made.clashes.flatMap((c): BookClash[] => {
      const at = c.made === null ? (c.theirs === null ? addressAt(b.model, c.base ?? { sheet: 0 as never, row: 0, col: 0 }) : addressAt(t.model, c.theirs)) : addressAt(model, c.made);
      const change = byItem.get(c.item);
      if (at === null || change === undefined) return [];
      return [{ id: change.id, part: change.part, ...at, base: textAt(b.model, c.base, c.of), theirs: textAt(t.model, c.theirs, c.of), now: textAt(n.model, c.now, c.of), stands: c.stands }];
    }),
    differs: changesOf(diffBooks(t.model, model)),
    notes: [...notesOf(made.did, thingsOf(made.did)), ...made.left.map((l) => leftOut(t.model, l, byItem.get(l.item))), ...(file === now ? [] : [...macroNotes(n.doc, changes, moved), ...signatureNotes(n.doc, "`now`")])],
  };
}
