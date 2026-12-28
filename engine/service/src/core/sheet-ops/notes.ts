// Notes ops, and the links of cells that go with them: each checked against the draft the batch applies to, then every
// sheet's notes and links written through one package plan. A cell that holds a note needs `expect`, its text now, so a note no read showed is not overwritten; a
// delete names a cell that holds a note. An item that says who writes, `by`, keeps every word under the name of whoever
// wrote it: one's own comment gets other words, and another person's goes for the new one. A threaded comment is written
// by such an item alone, as a thread, and by any other is kept as it is.
import type { RefusalReason, SheetEffect, SheetNoteFact } from "@agentic-office/contracts";
import { columnLetters, type OpId, type PartName, type SetNotes } from "@agentic-office/types";
import { foldLookalikes } from "@agentic-office/contracts/fold";
import { PartPlan } from "../deck-write/parts.ts";
import { linkTarget, writeLinks, type LinkWrite } from "../sheet-write/links.ts";
import { noteAfter, writeNotes, type NoteWrite } from "../sheet-write/notes.ts";
import { noteUnder, People, Threads } from "../sheet-write/threads.ts";
import { relationshipsOf } from "../opc/index.ts";
import { tokensOf } from "../refs/sheet-xml.ts";
import { relOfType } from "../sml/book-parts.ts";
import { readWorkbook, type Note, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { readComments } from "../sml/notes.ts";
import { writableSheet } from "./context.ts";
import type { SheetDraft } from "./types.ts";

export interface NotesDone {
  readonly book: SheetDraft;
  readonly parts: readonly PartName[];
  readonly facts: readonly SheetNoteFact[];
  readonly declared: NonNullable<SheetEffect["notes"]>;
}
type Failed = { readonly reason: RefusalReason; readonly index: number };
interface Numbered {
  readonly op: SetNotes;
  readonly id: OpId;
  readonly index: number;
}

const bad = (index: number, path: string, problem: string, expected: string): Failed => ({
  reason: { code: "invalid_input", issues: [{ path, problem, expected, didYouMean: null }] },
  index,
});
const folded = (s: string): string =>
  foldLookalikes(s.replace(/\s+/gu, " ").trim()).folded.toLowerCase();

/** The note a write meets, checked: an `expect` that names it, no thread but for one who says who writes, no delete of nothing. */
function checked(
  sheet: SheetModel,
  n: SetNotes["items"][number],
  k: number,
  index: number,
): Failed | { readonly had: boolean } {
  const at = `${columnLetters(n.at.col)}${n.at.row}`;
  const old = sheet.notes.find((x) => x.at.row === n.at.row && x.at.col === n.at.col);
  if (old === undefined && n.answer === true)
    return bad(index, `notes[${k}].at`, `${at} holds no comment to answer`, "a cell a read lists a comment on");
  if (old?.threaded === true && n.by === undefined)
    return bad(
      index,
      `notes[${k}]`,
      `${at} holds a threaded comment, kept as it is`,
      "a note on another cell",
    );
  if (old === undefined && n.text === null)
    return bad(
      index,
      `notes[${k}].at`,
      `${at} holds no note to delete`,
      "a cell a read lists a note on",
    );
  if (old !== undefined && (n.expect === undefined || folded(n.expect) !== folded(old.text)))
    return bad(
      index,
      `notes[${k}].expect`,
      `${at} holds the note "${old.text}"`,
      "expect with that text, to replace or delete it",
    );
  return { had: old !== undefined };
}

/** The words of the note that Excel keeps under a thread; null where there is none. */
function noteBelow({ doc }: SheetDraft, sheet: SheetModel, row: number, col: number): string | null {
  const part = relOfType(relationshipsOf(doc, sheet.part), "comments")?.part;
  return part == null ? null : (readComments(tokensOf(doc, part), part, sheet.key).find((n) => n.at.row === row && n.at.col === col)?.text ?? null);
}

/** What a write is to the note it meets. */
function asOf(n: Item, old: Note | undefined): NonNullable<NoteWrite["as"]> {
  if (n.answer === true) return "answer";
  return old?.author.trim() === n.by?.author.trim() ? "words" : "instead";
}

/** A thread's change, and the note that Excel keeps under it as it is then; null where the thread has no id to answer to. */
function threadWrite(threads: Threads, n: Item & { readonly by: NonNullable<Item["by"]> }, notes: readonly Note[], under: string | null): NoteWrite | null {
  const { row, col } = n.at;
  if (n.text === null) {
    threads.remove(row, col);
    return { row, col, text: null, author: "" };
  }
  const [words, as] = [n.text, asOf(n, notes[0])];
  const [first = "", ...answers] = notes.map((x) => x.text);
  const author = `tc=${threads.idOn(row, col) ?? ""}`;
  if (as === "answer") return threads.answer(row, col, words, n.by) ? { row, col, text: noteUnder(under, [first, ...answers, words]), author } : null;
  if (as === "words") {
    threads.reword(row, col, words);
    return { row, col, text: noteUnder(under, [words, ...answers]), author };
  }
  threads.remove(row, col);
  return { row, col, text: noteUnder(under, [words]), author: `tc=${threads.start(row, col, words, n.by)}`, as };
}

type Item = SetNotes["items"][number];
const sameCell = (a: Item, b: Item): boolean => a.at.row === b.at.row && a.at.col === b.at.col;

/** The links of a notes op as they are written, or the first that cannot be. */
function linksOf(model: WorkbookModel, sheet: SheetModel, op: SetNotes, index: number): readonly LinkWrite[] | Failed {
  const out: LinkWrite[] = [];
  for (const [k, n] of op.items.entries()) {
    if (n.link !== true) continue;
    const at = `${columnLetters(n.at.col)}${n.at.row}`;
    const { row, col } = n.at;
    const stands = sheet.hyperlinks.some((h) => h.at.top === row && h.at.left === col);
    if (n.text === null) {
      if (!stands) return bad(index, `notes[${k}].at`, `${at} holds no link to take off`, "a cell with a link");
      out.push({ row, col, target: null });
      continue;
    }
    const to = linkTarget(model, n.text);
    if ("why" in to) return bad(index, `notes[${k}].text`, to.why, to.expected);
    out.push({ row, col, target: to.target });
  }
  return out;
}

/**
 * Every notes op of the batch on `draft`, in the order sent, then the package written and read again. A new note that
 * names no author is by `author`.
 */
export function applyNotes(
  draft: SheetDraft,
  ops: readonly Numbered[],
  author: string,
): NotesDone | Failed {
  const plan = new PartPlan(draft.doc);
  const used: string[] = [];
  const people = new People(plan, draft.model, used);
  const facts: SheetNoteFact[] = [];
  const declared: NonNullable<SheetEffect["notes"]>[number][] = [];
  for (const o of ops) {
    const sheet = writableSheet(draft.model, o.op.sheet);
    if ("code" in sheet) return { reason: sheet, index: o.index };
    const writes: NoteWrite[] = [];
    const had = new Set<string>();
    let threads: Threads | null = null;
    const links = linksOf(draft.model, sheet, o.op, o.index);
    if ("reason" in links) return links;
    for (const [k, n] of o.op.items.entries()) {
      if (n.link === true) continue;
      if (o.op.items.findIndex((x) => x.link !== true && sameCell(x, n)) !== k)
        return bad(o.index, `notes[${k}].at`, "a cell is named twice", "each cell once in a call");
      const c = checked(sheet, n, k, o.index);
      if ("reason" in c) return c;
      if (c.had) had.add(`${n.at.row},${n.at.col}`);
      const { row, col } = n.at;
      const stands = sheet.notes.filter((x) => x.at.row === row && x.at.col === col);
      const [old] = stands;
      const write: NoteWrite = { row, col, text: n.text, author: n.by?.author ?? n.author ?? author, ...(n.by === undefined || old === undefined ? {} : { as: asOf(n, old) }) };
      if (old?.threaded === true && n.by !== undefined) {
        threads ??= new Threads(plan, sheet, people);
        const below = noteBelow(draft, sheet, row, col);
        // A program that knows threads alone keeps no note under one.
        if (below === null) had.delete(`${row},${col}`);
        const own = threadWrite(threads, { ...n, by: n.by }, stands, below);
        if (own === null) return bad(o.index, `notes[${k}].at`, "the comment has no id that an answer could name", "a new comment on the cell");
        if (below !== null || own.text !== null) writes.push(own);
      } else writes.push(write);
      const did = n.text === null ? "deleted" : c.had ? "changed" : "added";
      const at = `${columnLetters(n.at.col)}${n.at.row}`;
      facts.push({ op: o.id, sheet: sheet.name, at, did, text: n.text });
      // Of a thread its last comment is read back.
      const last = old?.threaded === true && write.as === "words" && stands.length > 1 ? stands.at(-1)?.text : old?.threaded === true ? n.text : n.text === null ? null : noteAfter(write, old);
      declared.push({ sheet: sheet.key, row, col, text: last ?? null });
    }
    threads?.finish();
    // A sheet's links stand before the drawing of its notes, and where it has neither, both go in at one place.
    if (links.length > 0) writeLinks(plan, sheet, links);
    if (writes.length > 0) writeNotes(plan, sheet, writes, had, used);
  }
  people.finish();
  const built = plan.build();
  if (!built.ok)
    return {
      reason: {
        code: "core_fault",
        guard: "post_write_check",
        id: `notes_write: ${built.refusal.detail}`,
      },
      index: ops[0]?.index ?? 0,
    };
  const read = readWorkbook(built.doc);
  if (!read.ok)
    return {
      reason: {
        code: "core_fault",
        guard: "post_write_check",
        id: `reread: ${read.refusal.detail}`,
      },
      index: ops[0]?.index ?? 0,
    };
  return { book: { doc: built.doc, model: read.model }, parts: built.parts, facts, declared };
}
