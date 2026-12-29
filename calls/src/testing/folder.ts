// A workbook's folder in memory: its files as `ao open` lays them out, lines of them typed otherwise, and the save of them.
import type { SheetReceiptNote, StructureFact } from "@agentic-office/contracts";
import type { SheetEdit, SheetLayout } from "@agentic-office/service/ao/xlsx";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import { saveBook } from "@agentic-office/service/folder/xlsx";
import { bookIn } from "../book/open.ts";
import { isReader, readerOf } from "../book/reader.ts";
import { inMemory, openTurn, type InMemory } from "../book/session.ts";

const AT = new Date("2026-11-23T12:00:00Z");
const NEVER = Number.POSITIVE_INFINITY;

export interface FolderSaved {
  readonly file: Uint8Array;
  /** A file of the folder as the save leaves it. */
  text(path: string): string;
  /** The lines of a sheet's cells, without the file's head. */
  rows(sheet?: string): string[];
  /** The workbook before the save and as it leaves it, and the edits it wrote. */
  readonly before: WorkbookModel;
  readonly model: WorkbookModel;
  readonly edits: readonly SheetEdit[];
  /** What each edit's answer says of the rows and columns that went in and out. */
  readonly structure: readonly StructureFact[];
  readonly notes: readonly SheetReceiptNote[];
  readonly said: readonly string[];
  /** The lines nothing was read from, and the edits refused. */
  readonly not: readonly string[];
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
  const files = new Map(Object.entries(typed).map(([path, to]) => [path, `${to((now.layout.files.get(path)?.text ?? "").trimEnd().split("\n")).join("\n")}\n`]));
  const filesOf = (at: InMemory, own: ReadonlyMap<string, string>): Parameters<typeof saveBook>[0]["files"] => ({ changed: [...own.keys()], text: (path) => own.get(path) ?? at.layout.files.get(path)?.text ?? null });
  const s = await saveBook<InMemory>({
    now,
    limit: { seconds: NEVER, left: () => NEVER },
    layoutMs: 0,
    files: filesOf(now, files),
    open: (from) => openTurn({ author: "Ann Teal", now: AT, reader, onlyAsked: false, limitMs: 60_000, left: () => 60_000 }, from),
    stepped: filesOf,
  });
  const text = (path: string): string => s.end.layout.files.get(path)?.text ?? "";
  return {
    file: s.end.file.bytes,
    text,
    before: now.book.model,
    model: s.end.book.model,
    edits: s.sent.applied.flatMap((a) => a.edits),
    rows: (sheet = s.end.book.model.sheets[0]?.name ?? "") => text(`sheets/${sheet}.md`).trimEnd().split("\n").filter((l) => /^(?:\d+ \||[A-Z]+\d+)/u.test(l)),
    structure: s.sent.applied.flatMap((a) => a.result.structure),
    notes: s.sent.applied.flatMap((a) => a.result.notes),
    said: [...s.notes, ...s.sent.said],
    not: [...s.problems.map((p) => `${p.file}: ${p.text}: ${p.why}`), ...s.sent.refused.map((r) => `${r.edit.kind === "tab" ? "" : r.edit.from.file}: ${JSON.stringify(r.reason)}`)],
  };
}
