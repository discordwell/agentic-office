// A workbook's folder in memory: its files as `ao open` lays them out, lines of them typed otherwise, and the save of them.
import type { SheetReceiptNote, StructureFact } from "@agentic-office/contracts";
import { withoutSigns, withSigns, type Problem, type SheetEdit, type SheetLayout } from "@agentic-office/service/ao/xlsx";
import type { CellInput, CellModel, CellValue, WorkbookModel } from "@agentic-office/service/core/sml";
import { saveBook, type Sent } from "@agentic-office/service/folder/xlsx";
import { columnLetters, parseA1, type XfIndex } from "@agentic-office/types";
import { bookIn } from "../book/open.ts";
import { isReader, readerOf } from "../book/reader.ts";
import { inMemory, openTurn, type InMemory } from "../book/session.ts";

const AT = new Date("2026-11-23T12:00:00Z");
const NEVER = Number.POSITIVE_INFINITY;

/** A workbook and the files of its folder. */
export interface Reading {
  readonly model: WorkbookModel;
  /** A file of the folder as it is laid out. */
  text(path: string): string;
  /** The lines of a sheet's cells, without the file's head. */
  rows(sheet?: string): string[];
  /** The lines of a file that are no remark. */
  lines(path: string): string[];
  /** Of a cell, "B2" of the first sheet or "Hires!B2": what is typed in it, a formula with its =; what it comes to; and its number format. */
  held(at: string): Plain;
  result(at: string): Plain;
  code(at: string): string;
}

export interface FolderSaved extends Reading {
  readonly file: Uint8Array;
  /** The workbook before the save, and the edits it wrote. */
  readonly before: WorkbookModel;
  readonly edits: readonly SheetEdit[];
  /** What each edit's answer says of the rows and columns that went in and out. */
  readonly structure: readonly StructureFact[];
  readonly notes: readonly SheetReceiptNote[];
  readonly said: readonly string[];
  /** The lines nothing was read from, and the edits refused. */
  readonly not: readonly string[];
  /** The same as the save gives them, and what it sent: what a receipt is written from. */
  readonly problems: readonly Problem[];
  readonly sent: Sent;
}

export type Plain = string | number | boolean | null;
const plain = (v: CellInput | CellValue | null | undefined): Plain =>
  v == null || v.kind === "empty" ? null : v.kind === "text" ? v.s : v.kind === "number" ? v.n : v.kind === "bool" ? v.b : v.kind === "error" ? v.e : v.text;

function cellIn(model: WorkbookModel, at: string): CellModel | undefined {
  const p = parseA1(at);
  if (!p.ok) throw new Error(at);
  return model.sheets.find((s, k) => (p.sheet === null ? k === 0 : s.name === p.sheet))?.cells.get(p.range.top, p.range.left);
}

/** Every cell of the first sheet that holds something, as it was typed. */
export const cells = (r: Reading): Record<string, Plain> =>
  Object.fromEntries((r.model.sheets[0]?.cells.rowNumbers() ?? []).flatMap((row) => (r.model.sheets[0]?.cells.row(row) ?? []).flatMap((c) => {
    const held = plain(c.input);
    return held === null ? [] : [[`${columnLetters(c.at.col)}${row}`, held] as const];
  })));

export function reading(model: WorkbookModel, text: (path: string) => string): Reading {
  return {
    model,
    text,
    rows: (sheet = model.sheets[0]?.name ?? "") => text(`sheets/${sheet}.md`).trimEnd().split("\n").filter((l) => /^(?:\d+ \||[A-Z]+\d+)/u.test(l)),
    lines: (path) => text(path).split("\n").filter((l) => l !== "" && !l.startsWith("# ")),
    held: (at) => plain(cellIn(model, at)?.input),
    result: (at) => plain(cellIn(model, at)?.cached),
    code: (at) => model.styles.xf(cellIn(model, at)?.xf ?? (0 as XfIndex))?.code ?? "",
  };
}

const opened = (bytes: Uint8Array): InMemory => {
  const r = bookIn(bytes);
  if (!r.ok) throw new Error(r.refused.said);
  return inMemory(r.file, r.book);
};

/** A sheet's file of a workbook's folder as it is laid out. */
export const sheetLaidOut = (bytes: Uint8Array, path: string): SheetLayout | undefined => opened(bytes).layout.sheets.get(path);

/** The folder saved with these files typed anew, each made of the lines it has. */
export async function folderSaved(bytes: Uint8Array, typed: Readonly<Record<string, (lines: string[]) => readonly string[]>>): Promise<FolderSaved> {
  const reader = readerOf({ now: AT });
  if (!isReader(reader)) throw new Error(reader.said);
  const now = opened(bytes);
  const files = new Map(Object.entries(typed).map(([path, to]) => [path, withoutSigns(`${to(withSigns(now.layout.files.get(path)?.text ?? "").trimEnd().split("\n")).join("\n")}\n`, path)]));
  const filesOf = (at: InMemory, own: ReadonlyMap<string, string>): Parameters<typeof saveBook>[0]["files"] => ({ changed: [...own.keys()], text: (path) => own.get(path) ?? at.layout.files.get(path)?.text ?? null });
  const s = await saveBook<InMemory>({
    now,
    limit: { seconds: NEVER, left: () => NEVER },
    layoutMs: 0,
    files: filesOf(now, files),
    open: (from) => openTurn({ author: "Ann Teal", now: AT, reader, onlyAsked: false, limitMs: 60_000, left: () => 60_000 }, from),
    stepped: filesOf,
  });
  return {
    ...reading(s.end.book.model, (path) => withSigns(s.end.layout.files.get(path)?.text ?? "")),
    file: s.end.file.bytes,
    before: now.book.model,
    edits: s.sent.applied.flatMap((a) => a.edits),
    problems: s.problems,
    sent: s.sent,
    structure: s.sent.applied.flatMap((a) => a.result.structure),
    notes: s.sent.applied.flatMap((a) => a.result.notes),
    said: [...s.notes, ...s.sent.said],
    not: [...s.problems.map((p) => `${p.file}: ${p.text}: ${p.why}`), ...s.sent.refused.map((r) => `${r.edit.kind === "tab" ? "" : r.edit.from.file}: ${JSON.stringify(r.reason)}`)],
  };
}
