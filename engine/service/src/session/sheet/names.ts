// Names on the wire: a sheet named as the model read it in draft `base`, through the renames since, and an A1
// address with its repairs noted. A call that names no sheet goes to the only worksheet; with two or more it is
// refused with the worksheets as candidates: the core does not guess a sheet.
import type {
  DraftCoordinates,
  RefusalReason,
  SheetReceiptNote,
} from "@agentic-office/contracts";
import {
  formatA1,
  parseA1,
  quoteSheet,
  type Area,
  type DraftRev,
  type RangeAt,
  type SheetKey,
} from "@agentic-office/types";
import type { SheetModel } from "../../core/sml/index.ts";
import type { SheetView } from "./types.ts";

/** Each draft's coordinates, in draft order. */
export function coordinatesOf(view: SheetView): DraftCoordinates[] {
  return view.history
    .flatMap((h) => (h.coordinates !== null && "shifts" in h.coordinates ? [h.coordinates] : []))
    .sort((a, b) => a.draft - b.draft);
}

/** The name each sheet had in draft `at`, by key: the current names with every later rename undone. */
export function namesAt(view: SheetView, at: DraftRev): Map<SheetKey, string> {
  const out = new Map<SheetKey, string>();
  for (const s of view.state.model.sheets) out.set(s.key, s.name);
  for (const s of view.base.model.sheets) if (!out.has(s.key)) out.set(s.key, s.name);
  const later = coordinatesOf(view)
    .filter((c) => c.draft > at)
    .reverse();
  for (const c of later) for (const r of [...c.renames].reverse()) out.set(r.sheet, r.from);
  return out;
}

/** Sheets this proposal added after `at`: a call names them under any base. */
export function addedSince(view: SheetView, at: DraftRev): Set<SheetKey> {
  return new Set(coordinatesOf(view).flatMap((c) => (c.draft > at ? c.added : [])));
}

export function worksheets(view: SheetView): SheetModel[] {
  return view.state.model.sheets.filter((s) => s.kind === "worksheet");
}

const notFound = (view: SheetView, sheet: string): RefusalReason => ({
  code: "sheet_not_found",
  sheet,
  candidates: worksheets(view).map((s) => s.name),
});

/** The sheet a name gives in draft `base`, case folded as Excel folds it; or the refusal. */
export function sheetNamed(
  view: SheetView,
  name: string,
  base: DraftRev,
): SheetKey | RefusalReason {
  const wanted = name
    .trim()
    .replace(/^'(.*)'$/u, "$1")
    .replaceAll("''", "'")
    .toLowerCase();
  for (const [key, n] of namesAt(view, base)) if (n.toLowerCase() === wanted) return key;
  for (const key of addedSince(view, base)) {
    const s = view.state.model.sheets.find((x) => x.key === key);
    if (s !== undefined && s.name.toLowerCase() === wanted) return key;
  }
  return notFound(view, name);
}

export interface CallSheet {
  /** The call's own `sheet`, or null when it named none. */
  readonly named: SheetKey | null;
  readonly base: DraftRev;
  readonly field: string;
}

/** The call's `sheet` field: the one it names, else null, refused when it names no sheet of the workbook. */
export function callSheet(
  view: SheetView,
  sheet: string | undefined,
  base: DraftRev,
): CallSheet | RefusalReason {
  if (sheet === undefined) return { named: null, base, field: "sheet" };
  const key = sheetNamed(view, sheet, base);
  return typeof key === "number" ? { named: key, base, field: "sheet" } : key;
}

/** The sheet an address lands on: its own, the call's, or the only worksheet, noted. */
export function sheetFor(
  view: SheetView,
  own: string | null,
  call: CallSheet,
  notes: SheetReceiptNote[],
): SheetKey | RefusalReason {
  if (own !== null) return sheetNamed(view, own, call.base);
  if (call.named !== null) return call.named;
  const [only, ...more] = worksheets(view);
  if (only === undefined || more.length > 0) return notFound(view, "");
  if (!notes.some((n) => n.note === "sheet_defaulted"))
    notes.push({ note: "sheet_defaulted", field: call.field, to: only.name });
  return only.key;
}

export interface Address {
  readonly range: RangeAt;
  readonly whole: "rows" | "cols" | null;
  /** The address as the model's draft names it, with no sheet: "D6". */
  readonly text: string;
}

/** An A1 address in draft `base`, its $ and case repaired and noted, on the sheet sheetFor gives. */
export function addressOf(
  view: SheetView,
  text: string,
  call: CallSheet,
  field: string,
  notes: SheetReceiptNote[],
): Address | RefusalReason {
  const p = parseA1(text);
  if (!p.ok)
    return {
      code: "address_malformed",
      given: text,
      why: p.why,
      didYouMean: p.didYouMean,
    };
  const sheet = sheetFor(view, p.sheet, call, notes);
  if (typeof sheet !== "number") return sheet;
  const plain = formatA1(p.range, null);
  const bare = text.includes("!") ? text.slice(text.lastIndexOf("!") + 1) : text;
  if (bare.trim() !== plain)
    notes.push({ note: "address_normalized", field, from: bare.trim(), to: plain });
  return { range: { sheet, ...p.range }, whole: p.whole, text: plain };
}

/** "Lines!D6" with the sheet's current name, quoted as it needs. */
export function a1(view: SheetView, sheet: SheetKey, area: Area): string {
  const name = view.state.model.sheets.find((s) => s.key === sheet)?.name ?? String(sheet);
  return `${quoteSheet(name)}!${formatA1(area, null)}`;
}
