// delete_sheet: expectUsed equal to the sheet's used range, another visible sheet left, and nothing elsewhere
// reading the sheet: no formula, defined name, conditional-format or validation formula, chart series, table formula
// or structured reference to a table on it (would_break_references), and no kept part no holder rewrites that reads
// it or sits on it (kept_part_refers). The names scoped to the sheet go first, through the names holder; then the
// <sheet>, its relationship, its content type, and every part only it reaches (its tables, notes, drawings and
// charts), and the rest of the workbook's positions are renumbered.
import type { RefusalReason } from "@agentic-office/contracts";
import { formatA1, parseA1 } from "@agentic-office/types";
import { relationshipsPartOf, replaceParts, withoutParts } from "../../opc/index.ts";
import { wouldBreak } from "../../refs/refusals.ts";
import { written } from "../../refs/step.ts";
import type { SheetRemoval } from "../../refs/index.ts";
import { readWorkbook, type SheetModel } from "../../sml/index.ts";
import { shownAt } from "../context.ts";
import type { SheetDraft } from "../types.ts";
import { deletedBook, goneWith } from "./book.ts";
import {
  factOf,
  fault,
  rewritten,
  tabSheet,
  type TabCall,
  type TabEditOp,
  type TabStep,
} from "./step.ts";

type Delete = Extract<TabEditOp, { readonly op: "delete_sheet" }>;

export const usedText = (s: SheetModel): string => (s.used === null ? "" : formatA1(s.used, null));

/** expectUsed names the sheet's used range: "A1:F213", with "$" and case as the agent likes; "" for an empty sheet. */
function usedMatches(s: SheetModel, sent: string): boolean {
  const want = usedText(s);
  if (sent.trim() === "" || want === "") return sent.trim() === want;
  const p = parseA1(sent.trim());
  return p.ok && p.sheet === null && formatA1(p.range, null) === want;
}

function mismatch(book: SheetDraft, s: SheetModel, sent: string): RefusalReason {
  const now = shownAt(book.model, s, { sheet: s.key, row: 1, col: 1 });
  const used = usedText(s);
  return {
    code: "expected_value_mismatch",
    at: s.name,
    expect: sent,
    now: { ...now, at: used, shown: used, raw: used, formula: null, flags: ["used_range"] },
    label: null,
    header: null,
    holders: [],
  };
}

/** The kept parts that go with the sheet, as the receipt lists them. */
function goneParts(book: SheetDraft, gone: ReadonlySet<string>): string[] {
  return book.model.kept.filter((k) => gone.has(k.part.toLowerCase())).map((k) => k.description);
}

/** `breaks`: a formula that reads the sheet is left with #REF!, as Excel leaves it. */
export function deleteStep(book: SheetDraft, op: Delete, call: TabCall, breaks = false): TabStep | RefusalReason {
  const sheet = tabSheet(book, op.sheet);
  if ("code" in sheet) return sheet;
  if (!usedMatches(sheet, op.expectUsed)) return mismatch(book, sheet, op.expectUsed);
  if (!book.model.sheets.some((s) => s.key !== sheet.key && s.state === "visible"))
    return { code: "last_visible_sheet", sheet: sheet.name };
  const c: SheetRemoval = {
    kind: "delete_sheet",
    op: call.id,
    index: call.index,
    sheet: sheet.key,
    name: sheet.name,
    position: book.model.sheets.indexOf(sheet),
    ...(breaks ? { breaks: true as const } : {}),
  };
  const rw = rewritten(book, c);
  if ("code" in rw) return rw;
  if (rw.broken.length > 0 && !breaks) return wouldBreak(c, rw.broken);
  const scoped = written(book, rw.edits, "delete_names");
  if ("code" in scoped) return scoped;
  const gone = sheet.part === null ? [] : goneWith(scoped.doc, sheet.part);
  const all = [...gone, ...gone.map((p) => relationshipsPartOf(p))];
  const edits = deletedBook(scoped.doc, scoped.model, sheet.key, gone);
  const replaced = replaceParts(scoped.doc, edits);
  const out = replaced.ok ? withoutParts(replaced.doc, all) : replaced;
  if (!out.ok) return fault(`delete_sheet: ${out.refusal.reason}: ${out.refusal.detail}`);
  const read = readWorkbook(out.doc);
  if (!read.ok) return fault(`delete_sheet reread: ${read.refusal.reason}: ${read.refusal.detail}`);
  const lower = new Set(gone.map((p) => p.toLowerCase()));
  return {
    book: { doc: out.doc, model: read.model },
    parts: [...rw.edits, ...edits].map((e) => e.part).concat(all),
    fact: factOf(call.id, `${sheet.name} deleted`, rw, [...rw.removed, ...goneParts(book, lower)]),
    rename: null,
    removed: { sheet: sheet.key, op: call.id },
    lost: rw.cells.map((x) => x.at),
  };
}
