// A save's second step (again.ts) reads the workbook as its first left it, where a sheet the save renamed has its new
// name alone. The edits name each sheet as laid out, and their formulas by either name: here each names it as it is now,
// and what became of the step's lines is said of the edits as given.
import type { SheetEdit } from "@agentic-office/service/ao/xlsx";
import { renameSheet } from "@agentic-office/service/core/formula";
import type { WorkbookModel } from "@agentic-office/service/core/sml";
import type { Sent } from "./send.ts";

interface Rename {
  readonly from: string;
  readonly to: string;
}

const renamesOf = (sent: Sent): Rename[] =>
  sent.applied
    .flatMap((a) => a.edits)
    .flatMap((e) =>
      e.kind === "tab" && e.item.rename !== undefined && e.item.to !== undefined
        ? [{ from: e.item.rename, to: e.item.to }]
        : [],
    );

/** A formula, with its "=" or without, or a cell's address that names its sheet, each sheet by its name now. */
const inFormula = (text: string, renames: readonly Rename[]): string =>
  renames.reduce((f, r) => {
    const head = f.startsWith("=") ? "=" : "";
    const now = renameSheet(f.slice(head.length), r.from, r.to);
    return now === null ? f : `${head}${now.text}`;
  }, text);

function renamedEdit(e: SheetEdit, renames: readonly Rename[], sheet: string): SheetEdit {
  const formula = (f: string): string => inFormula(f, renames);
  switch (e.kind) {
    case "set": {
      const typed = typeof e.value === "string" && e.value.startsWith("=");
      const down = e.down === undefined ? {} : { down: { ...e.down, formula: formula(e.down.formula) } };
      return { ...e, sheet, ...(typed ? { value: formula(e.value) } : {}), ...down };
    }
    case "fill":
      return { ...e, sheet, formula: formula(e.formula) };
    case "look": {
      const like = e.target.like;
      return { ...e, sheet, target: like === undefined ? e.target : { ...e.target, like: formula(like) } };
    }
    case "tab":
      return e;
    default:
      return { ...e, sheet };
  }
}

export interface Renamed {
  readonly model: WorkbookModel;
  readonly edits: readonly SheetEdit[];
  readonly sent: Sent;
  /** A step's answer with each edit as the save gave it. */
  readonly given: (sent: Sent) => Sent;
}

/** The workbook as laid out, the save's edits and what is sent of them so far, each sheet by the name it has now. */
export function afterRenames(model: WorkbookModel, edits: readonly SheetEdit[], sent: Sent): Renamed {
  const renames = renamesOf(sent);
  if (renames.length === 0) return { model, edits, sent, given: (s) => s };
  const now = (name: string): string => renames.find((r) => r.from === name)?.to ?? name;
  const as = new Map<SheetEdit, SheetEdit>();
  const back = new Map<SheetEdit, SheetEdit>();
  const renamed = (e: SheetEdit): SheetEdit => {
    const has = as.get(e);
    if (has !== undefined || e.kind === "tab") return has ?? e;
    const made = renamedEdit(e, renames, now(e.sheet));
    as.set(e, made);
    back.set(made, e);
    return made;
  };
  const through = (s: Sent, of: (e: SheetEdit) => SheetEdit): Sent => ({
    applied: s.applied.map((a) => ({
      ...a,
      edits: a.edits.map(of),
      ...(a.apart === undefined ? {} : { apart: a.apart.map(of) }),
    })),
    refused: s.refused.map((r) => ({ ...r, edit: of(r.edit) })),
    said: s.said,
    same: s.same.map(of),
  });
  return {
    model: { ...model, sheets: model.sheets.map((s) => ({ ...s, name: now(s.name) })) },
    edits: edits.map(renamed),
    sent: through(sent, renamed),
    given: (s) => through(s, (e) => back.get(e) ?? e),
  };
}
