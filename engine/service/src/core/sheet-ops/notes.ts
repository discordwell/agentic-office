// Notes ops, and the links of cells that go with them: each checked against the draft the batch applies to, then every
// sheet's notes and links written through one package plan. A cell that holds a note needs `expect`, its text now, so a note no read showed is not overwritten; a
// threaded comment is kept as it is; a delete names a cell that holds a note.
import type { RefusalReason, SheetEffect, SheetNoteFact } from "@agentic-office/contracts";
import { columnLetters, type OpId, type PartName, type SetNotes } from "@agentic-office/types";
import { foldLookalikes } from "@agentic-office/contracts/fold";
import { PartPlan } from "../deck-write/parts.ts";
import { linkTarget, writeLinks, type LinkWrite } from "../sheet-write/links.ts";
import { writeNotes, type NoteWrite } from "../sheet-write/notes.ts";
import { readWorkbook, type SheetModel, type WorkbookModel } from "../sml/index.ts";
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

/** The note a write meets, checked: an `expect` that names it, no thread, no delete of nothing. */
function checked(
  sheet: SheetModel,
  n: SetNotes["items"][number],
  k: number,
  index: number,
): Failed | { readonly had: boolean } {
  const at = `${columnLetters(n.at.col)}${n.at.row}`;
  const old = sheet.notes.find((x) => x.at.row === n.at.row && x.at.col === n.at.col);
  if (old?.threaded === true)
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
  const facts: SheetNoteFact[] = [];
  const declared: NonNullable<SheetEffect["notes"]>[number][] = [];
  for (const o of ops) {
    const sheet = writableSheet(draft.model, o.op.sheet);
    if ("code" in sheet) return { reason: sheet, index: o.index };
    const writes: NoteWrite[] = [];
    const had = new Set<string>();
    const links = linksOf(draft.model, sheet, o.op, o.index);
    if ("reason" in links) return links;
    for (const [k, n] of o.op.items.entries()) {
      if (n.link === true) continue;
      if (o.op.items.findIndex((x) => x.link !== true && sameCell(x, n)) !== k)
        return bad(o.index, `notes[${k}].at`, "a cell is named twice", "each cell once in a call");
      const c = checked(sheet, n, k, o.index);
      if ("reason" in c) return c;
      if (c.had) had.add(`${n.at.row},${n.at.col}`);
      writes.push({ row: n.at.row, col: n.at.col, text: n.text, author: n.author ?? author });
      const did = n.text === null ? "deleted" : c.had ? "changed" : "added";
      const at = `${columnLetters(n.at.col)}${n.at.row}`;
      facts.push({ op: o.id, sheet: sheet.name, at, did, text: n.text });
      declared.push({ sheet: sheet.key, row: n.at.row, col: n.at.col, text: n.text });
    }
    // A sheet's links stand before the drawing of its notes, and where it has neither, both go in at one place.
    if (links.length > 0) writeLinks(plan, sheet, links);
    if (writes.length > 0) writeNotes(plan, sheet, writes, had, used);
  }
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
