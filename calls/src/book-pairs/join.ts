// join for workbooks: what somebody made of a file, put onto another version of it.
import { bookRecorded, packAhead, savePackage, unreadPart } from "@agentic-office/service/core";
import { joinBooks as joined, type JoinClash, type LeftOut, type Spot, type ThingClash } from "@agentic-office/service/core/book-join";
import { diffBooks, thingsOf } from "@agentic-office/service/core/book-pairs";
import type { Habits, WorkbookModel } from "@agentic-office/service/core/sml";
import { unknownIds } from "../change-id.ts";
import { macroNotes, signatureNotes } from "../kept.ts";
import type { JoinOptions, Note, Refused, Versions } from "../types.ts";
import { changesOf, movedOf, toldOf } from "./changes.ts";
import { notesOf, unsaidNotes } from "./compare.ts";
import { unanswered } from "./counted.ts";
import { bookReady, written } from "../book/open.ts";
import { calculator } from "../book/calculator.ts";
import { isReader, nowIn, readerOf } from "../book/reader.ts";
import { emptyNotes, LIMIT_MS, whyEmpty, withReason } from "../book/empty.ts";
import { addressOf, blockOrder, cellLine, colLine, colsText, orderLine, rowLine, rowsText } from "./lines.ts";
import type { BookChange, BookClash, BookJoined } from "../book/types.ts";
import { cellKey } from "@agentic-office/service/ao/xlsx";
import { formatA1, quoteSheet } from "@agentic-office/types";

/** The longest a timer runs. */
const LONGEST_MS = 2 ** 31 - 1;

/** A cell's, a row's or a column's address in a file, "Hires!B7"; a sheet's is its name. */
function addressAt(m: WorkbookModel, at: Spot): { readonly line: string; readonly sheet: string; readonly cells: string | null } | null {
  const s = m.sheets.find((x) => x.key === at.sheet);
  if (s === undefined) return null;
  const { row, col, to = col } = at;
  const end = at.last ?? (row > 0 ? row : col);
  const cells = row > 0 && col > 0 ? (to === col && end === row ? cellKey(row, col) : `${cellKey(row, col)}:${cellKey(end, to)}`) : row > 0 ? rowsText(row, end) : col > 0 ? colsText(col, end) : null;
  return { line: cells === null ? s.name : addressOf(s, cells), sheet: s.name, cells };
}

function textAt(m: WorkbookModel, at: Spot | null, of: JoinClash["of"], habits: Habits | undefined): string | null {
  const s = m.sheets.find((x) => x.key === at?.sheet);
  if (s === undefined || at === null) return null;
  if (of === "sheet") return s.name;
  const { row, col, to } = at;
  if (of === "order") return col > 0 && to !== undefined ? blockOrder(s, { top: row, bottom: at.last ?? row, left: col, right: to }) : row > 0 ? orderLine(s, row, at.last ?? row) : `columns ${colsText(col, at.last ?? col)}`;
  if (of === "row") return to === undefined ? rowLine(m, s, row) : s.cells.row(row).filter((c) => c.at.col >= col && c.at.col <= to && (c.input.kind !== "empty" || c.cached !== null)).map((c) => cellLine(m, c)).join(" · ");
  if (of === "column") return colLine(m, s, at.col, habits);
  const c = s.cells.get(at.row, at.col);
  return c === undefined ? null : cellLine(m, c);
}

const WHY: Readonly<Record<string, string>> = {
  kept_cell: "it belongs to an array, a data table or a PivotTable, which no single cell of is written",
  formula_unread: "its formula is one that ao does not write",
  over_another: "another one of its kind stands on these cells",
  under_merge: "the file has merged this cell with others, which hide it",
  holds_values: "some of these cells hold something in the file, which merged they would hide",
  name_taken: "the file has another thing of its name",
  pivot_made: "a PivotTable is made in Excel, over the list it counts",
  block_moved: "both files have the cells round it moved, each its own way, and those of the file stand",
  chart_sheet: "a chart that is a sheet of its own stays in its file: moved onto a sheet with cells, in Excel, it comes over",
  read_by_formulas: "formulas of the file name the table",
  filled_by_query: "a query fills the table",
  kept_part_refers: "something in the file that ao does not rewrite, as a PivotTable, stands on these cells",
};

/** Where a thing beside the cells is in the file made, by the line its change has: "rules:Hires!D2:D5". */
function placeOf(m: WorkbookModel, c: ThingClash, change: BookChange): { readonly line: string; readonly sheet: string | null; readonly cells: string | null } {
  const s = m.sheets.find((x) => x.key === c.sheet);
  const cells = c.over.length === 0 ? change.cells : c.over.map((a) => formatA1(a, null)).join(" ");
  if (s === undefined || change.sheet === null) return { line: change.line, sheet: null, cells: null };
  if (change.part === "sheets") return { line: s.name, sheet: s.name, cells: null };
  const [, kind = "", at = ""] = /^([a-z]+:)?.*?(![^!]*)?$/u.exec(change.line) ?? [];
  return { line: `${kind}${quoteSheet(s.name)}${change.cells === null ? at : `!${cells}`}`, sheet: s.name, cells: change.cells === null ? null : cells };
}

function leftOut(theirs: WorkbookModel, l: LeftOut, change: BookChange | undefined): Note {
  const at = l.at === null ? null : addressAt(theirs, l.at);
  const code = typeof l.why === "string" ? l.why : l.why.code;
  const line = change?.line ?? at?.line ?? null;
  return { code: "not_brought", line, said: `${line ?? "A change"} did not come over: ${WHY[code] ?? `the file does not take it (${code})`}. \`differs\` has it.` };
}

const BROKEN = "#REF!";
/** The cells whose formulas read what the other side took out, as Excel leaves them. */
function readsGone(changes: readonly BookChange[]): Note[] {
  const all = [...new Set(changes.flatMap((c) => {
    const had = new Set(c.held.filter((x) => x.formula?.includes(BROKEN) === true).map((x) => x.cell));
    // A row that is new has it where its side did not have it: the other list of changes tells that.
    return c.kind === "added" || c.sheet === null ? [] : c.holds.filter((x) => x.formula?.includes(BROKEN) === true && (had.size === 0 || !had.has(x.cell))).map((x) => `${quoteSheet(x.sheet)}!${x.cell}`);
  }))];
  const [first] = all;
  return first === undefined ? [] : [{ code: "reads_gone", line: first, said: `The formula in ${first}${all.length === 1 ? "" : ` and ${all.length - 1} more`} reads cells that one side took out while the other had it read them: it says ${BROKEN} there, as Excel would.` }];
}

export async function joinWorkbooks({ base, theirs, now }: Versions, { prefer = "now", only, now: day = new Date(), limitMs = LIMIT_MS, country, timeZone }: JoinOptions): Promise<BookJoined | Refused> {
  const reader = readerOf({ country, timeZone, now: day });
  if (!isReader(reader)) return { ok: false, refused: [reader] };
  const first = await bookReady(base);
  const [second, third] = [await bookReady(theirs, first), await bookReady(now, first)];
  const files = [first, second, third];
  const [b, t, n] = files.flatMap((f) => (f.ok ? [f.book] : []));
  if (b === undefined || t === undefined || n === undefined) return { ok: false, refused: files.flatMap((f) => (f.ok ? [] : [f.refused])).slice(0, 1) };
  const told = toldOf(diffBooks(b.model, t.model), reader.habits);
  const byItem = new Map(told.map((x) => [x.item, x.change]));
  /** The change of an item; of a row that is told by its cells, the first of these. */
  const changeOf = (item: string): BookChange | undefined => byItem.get(item) ?? told.find((x) => x.item.startsWith(`${item} `))?.change;
  const unknown = (only ?? []).filter((id) => !told.some((x) => x.change.id === id));
  const wanted = only === undefined ? null : new Set(told.filter((x) => only.includes(x.change.id)).map((x) => x.item));
  const isWanted = (item: string): boolean => wanted === null || wanted.has(item);
  const attempt = async (leavesBlocks: boolean) => {
    const made = await joined({
      base: b,
      theirs: t,
      now: n,
      prefer,
      wants: isWanted,
      isAll: wanted === null,
      leavesBlocks,
      reckoning: { calculator: calculator(), deadlineMs: Math.min(limitMs, LONGEST_MS), today: day.toISOString().slice(0, 10), whose: { region: reader.region, now: nowIn(n.model, reader) } },
    });
    const { model } = made.book;
    const d = diffBooks(n.model, model);
    const why = whyEmpty(made.recalc === null ? [] : [made.recalc], limitMs);
    const [changes, moved] = [changesOf(d, reader.habits).map((c) => withReason(c, why)), movedOf(d)];
    /** What `now` did beside the cells, for the clashes there. */
    const byNow = new Map(made.clashes.some((c) => c.of === "thing") ? toldOf(made.meanwhile, reader.habits).map((x) => [x.item, x.change]) : []);
    const texts = [
      ...made.clashes.flatMap((c) => { const its = changeOf(c.item); const own = c.of === "thing" && c.its !== null ? byNow.get(c.its) : undefined; return [its?.was ?? null, its?.now ?? null, own?.was ?? null, own?.now ?? null, ...(c.of === "thing" ? [] : [textAt(b.model, c.base, c.of, reader.habits), textAt(t.model, c.theirs, c.of, reader.habits), textAt(n.model, c.now, c.of, reader.habits)])]; }),
      ...made.left.flatMap((l) => { const its = changeOf(l.item); return [its?.was ?? null, its?.now ?? null]; }),
    ];
    return { made, model, changes, moved, byNow, fault: unanswered({ made, model, did: told.filter((x) => isWanted(x.item)).map((x) => x.change), done: changes, told: texts }) };
  };
  let tried = await attempt(false);
  // Two lists side by side that both sides moved, each its own way: what `theirs` did to them stays out, and is told.
  if (tried.fault !== null && tried.made.hasBlocks) tried = await attempt(true);
  const { made, model, changes, moved, byNow, fault } = tried;
  if (fault !== null) return { ok: false, refused: [fault] };
  const doc = made.book.doc === n.doc ? n.doc : bookRecorded(made.book.doc, made.book.model);
  if (doc !== n.doc) await packAhead(doc);
  const file = doc === n.doc ? now : savePackage(doc);
  if (file !== now) {
    const unread = unreadPart(now, file, doc);
    if (unread !== null) throw new Error(`the join would leave ${unread.part} so that no program opens it whole (${unread.detail})`);
    written(file, made.book, third.file);
  }
  const back = diffBooks(t.model, model);
  const differs = changesOf(back, reader.habits);
  return {
    ok: true,
    format: "workbook",
    file,
    changes,
    moved,
    movedFromTheirs: movedOf(back),
    clashes: made.clashes.flatMap((c): BookClash[] => {
      if (c.of === "thing") {
        const [its, own] = [changeOf(c.item), c.its === null ? null : byNow.get(c.its)];
        // Something of it that its line has no word for is another in `now`: the line is as it was.
        return its === undefined || own === undefined ? [] : [{ id: its.id, part: its.part, ...placeOf(model, c, its), base: its.was, theirs: its.now, now: own === null ? its.was : own.now, stands: c.stands }];
      }
      const at = c.made === null ? (c.theirs === null ? addressAt(b.model, c.base ?? { sheet: 0 as never, row: 0, col: 0 }) : addressAt(t.model, c.theirs)) : addressAt(model, c.made);
      const change = changeOf(c.item);
      if (at === null || change === undefined) return [];
      return [{ id: change.id, part: change.part, ...at, base: textAt(b.model, c.base, c.of, reader.habits), theirs: textAt(t.model, c.theirs, c.of, reader.habits), now: textAt(n.model, c.now, c.of, reader.habits), stands: c.stands }];
    }),
    differs,
    notes: [
      ...unknownIds(unknown),
      ...notesOf(made.did, thingsOf(made.did)),
      ...unsaidNotes(b, t, made.did, ", and it did not come over"),
      ...emptyNotes(made.recalc, limitMs),
      ...made.left.map((l) => leftOut(t.model, l, changeOf(l.item))),
      ...readsGone([...changes, ...differs]),
      ...(file === now ? [] : [...macroNotes(n.doc, changes, moved), ...signatureNotes(n.doc, "`now`")]),
    ],
  };
}
