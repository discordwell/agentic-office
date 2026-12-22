// Adding, hiding and unhiding sheets, and the one the workbook opens on. A new sheet's name has at most 31 characters, none of: \ / ? * [ ], no
// apostrophe at either end, is not "History", and is unused without regard to case. A hide leaves another visible
// sheet. Renaming, moving and deleting are in sheet-ops/tabs, which names a sheet by these rules too, and so is what a
// new sheet that copies another takes from it (tabs/copy.ts).
import type { OpenDocument, RefusalReason } from "@agentic-office/contracts";
import type { SheetKey, TabOp } from "@agentic-office/types";
import { addSheetEdits, openedEdits, visibilityEdits } from "../sheet-write/index.ts";
import type { PartEdit } from "../opc/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import { copiedSheet, type CopyMade } from "./tabs/copy.ts";

export type SheetTabOp = Extract<
  TabOp,
  { readonly op: "add_sheet" | "hide_sheet" | "unhide_sheet" | "open_sheet" }
>;

export type NameWhy = Extract<RefusalReason, { code: "sheet_name_invalid" }>["why"];

const BAD = /[:\\/?*[\]]/u;
const BAD_ALL = /[:\\/?*[\]]/gu;
const MAX = 31;

/** The names a workbook's sheets have. */
export interface SheetsNamed {
  readonly sheets: readonly { readonly name: string }[];
}

function taken(model: SheetsNamed, name: string): boolean {
  return model.sheets.some((s) => s.name.toLowerCase() === name.toLowerCase());
}

export function nameWhy(model: SheetsNamed, name: string): NameWhy | null {
  if (name.trim() === "") return "empty";
  if (name.length > MAX) return "too_long";
  if (BAD.test(name)) return "bad_character";
  if (name.startsWith("'") || name.endsWith("'")) return "apostrophe";
  if (name.toLowerCase() === "history") return "reserved";
  return taken(model, name) ? "taken" : null;
}

/** A name the rules allow, as near the one sent as it can be. */
export function freeName(model: SheetsNamed, name: string): string {
  const clean =
    name
      .replace(BAD_ALL, "")
      .replace(/^'+|'+$/gu, "")
      .trim()
      .slice(0, MAX) || "Sheet";
  const ok = (n: string): boolean => nameWhy(model, n) === null;
  if (ok(clean)) return clean;
  for (let k = 2; ; k++) {
    const suffix = ` (${k})`;
    const next = `${clean.slice(0, MAX - suffix.length)}${suffix}`;
    if (ok(next)) return next;
  }
}

const visible = (model: WorkbookModel, key: SheetKey): boolean =>
  model.sheets.some((s) => s.key !== key && s.state === "visible");

export type TabPlan =
  | {
      readonly ok: true;
      readonly edits: readonly PartEdit[];
      readonly added: SheetKey | null;
      /** What a copied sheet holds, and its formulas, which are worked out again. */
      readonly copy?: CopyMade;
    }
  | { readonly ok: false; readonly reason: RefusalReason };

/** One sheet operation against the workbook as the batch has left it. */
export function planTab(doc: OpenDocument, model: WorkbookModel, op: SheetTabOp): TabPlan {
  if (model.strict)
    return {
      ok: false,
      reason: { code: "unsupported_in_v1", capability: "strict_write", anchor: null },
    };
  const missing = (key: SheetKey): TabPlan => ({
    ok: false,
    reason: {
      code: "sheet_not_found",
      sheet: String(key),
      candidates: model.sheets.map((s) => s.name),
    },
  });
  if (op.op === "add_sheet") {
    const why = nameWhy(model, op.name);
    if (why !== null)
      return {
        ok: false,
        reason: { code: "sheet_name_invalid", name: op.name, why, free: freeName(model, op.name) },
      };
    if (op.after !== null && !model.sheets.some((s) => s.key === op.after))
      return missing(op.after);
    if (op.like !== undefined) {
      const copy = copiedSheet({ doc, model }, { ...op, like: op.like });
      return "code" in copy
        ? { ok: false, reason: copy }
        : { ok: true, edits: copy.edits, added: copy.key, copy };
    }
    const added = addSheetEdits(doc, model, op.name, op.after);
    return { ok: true, edits: added.edits, added: added.key };
  }
  const sheet = model.sheets.find((s) => s.key === op.sheet);
  if (sheet === undefined) return missing(op.sheet);
  if (op.op === "open_sheet") {
    if (sheet.state !== "visible" || model.opens === sheet.key)
      return { ok: false, reason: { code: "no_change", index: 0, why: "already_formatted" } };
    return { ok: true, edits: openedEdits(doc, model, sheet.key), added: null };
  }
  const hide = op.op === "hide_sheet";
  if (hide ? sheet.state !== "visible" : sheet.state === "visible")
    return { ok: false, reason: { code: "no_change", index: 0, why: "already_formatted" } };
  if (hide && !visible(model, sheet.key))
    return { ok: false, reason: { code: "last_visible_sheet", sheet: sheet.name } };
  return {
    ok: true,
    edits: visibilityEdits(doc, model, sheet.key, hide ? "hidden" : "visible"),
    added: null,
  };
}
