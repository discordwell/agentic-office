// What followed the turn's line ops, for the card and the record: each formula, name, highlight, dropdown
// and chart the write answers said was rewritten or grown, and what went with deleted lines, read from the base and
// the draft by the write answers' own rules (structure.ts): a formula whose text changed, a fill once by its column's
// formula, a rule by its range. Things are named as a person names them.
import type { SheetCard } from "@agentic-office/contracts";
import {
  columnLetters,
  formatA1,
  quoteSheet,
  type CellAt,
  type DraftRev,
  type RangeAt,
} from "@agentic-office/types";
import { addressOf, keyOf } from "../../core/calc/index.ts";
import { mapForward, mapRangeForward } from "../../core/refs/map.ts";
import { textOf } from "../../core/regions/grid.ts";
import { labelOf, placeOf, sheetOf } from "../../core/sheet-ops/context.ts";
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import type { SheetDiff } from "./diff.ts";
import { coordinatesOf } from "./names.ts";
import { fillsChanged, isFillRow, whereOf } from "./structure.ts";
import type { SheetView } from "./types.ts";

type Followed = Pick<SheetCard, "rewritten" | "followed" | "grownRules" | "removed">;

const formulaOf = (c: CellModel | undefined): string | null =>
  c?.input.kind === "formula" ? c.input.text : null;
const cellAt = (m: WorkbookModel, at: CellAt): CellModel | undefined =>
  m.sheets.find((s) => s.key === at.sheet)?.cells.get(at.row, at.col);
const areas = (at: readonly RangeAt[]): string => at.map((r) => formatA1(r, null)).join(" ");
const cellsIn = (at: readonly RangeAt[]): number =>
  at.reduce((n, r) => n + (r.bottom - r.top + 1) * (r.right - r.left + 1), 0);
const short = (t: string): string => (t.length > 120 ? `${t.slice(0, 119)}…` : t);
const AND = new Intl.ListFormat("en", { type: "conjunction" });

/**
 * A cell's row label and column header, as placeOf gives them, else what the sheet offers: the nearest text to its
 * left in its row, the nearest text above it in its column. Null: none.
 */
export function nearPlaceOf(
  m: WorkbookModel,
  at: CellAt,
): { readonly label: string | null; readonly header: string | null } {
  const p = placeOf(m, at);
  const s = sheetOf(m, at.sheet);
  if (s === undefined) return p;
  let label = p.label;
  for (let c = at.col - 1; label === null && c >= 1; c--) label = textOf(s.cells.get(at.row, c));
  let header = p.header;
  for (let r = at.row - 1; header === null && r >= 1; r--) header = textOf(s.cells.get(r, at.col));
  return { label, header };
}

/** A base sheet's deleted rows or columns as a person names them: 'rows 10 and 11 ("Grit removal, ridge" and...)'. */
export function deletedLines(view: SheetView, sheet: SheetModel): string[] {
  const history = coordinatesOf(view);
  const gone = (at: CellAt): boolean => {
    const m = mapForward(at, 0 as DraftRev, view.draft, history);
    return !m.ok && m.why === "line_deleted";
  };
  const base = view.base.model;
  const rows = sheet.cells.rowNumbers().filter((r) => gone({ sheet: sheet.key, row: r, col: 1 }));
  const cols = [
    ...new Set(sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).map((c) => c.at.col))),
  ]
    .sort((a, b) => a - b)
    .filter((c) => gone({ sheet: sheet.key, row: 1, col: c }));
  const named = (labels: readonly (string | null)[]): string => {
    const said = labels.filter((l): l is string => l !== null).map((l) => `"${l}"`);
    return said.length === 0 ? "" : ` (${AND.format(said)})`;
  };
  const rowWords = (n: readonly number[]) =>
    `${n.length === 1 ? "row" : "rows"} ${AND.format(n.map(String))} deleted${named(n.map((r) => labelOf(base, sheet, { sheet: sheet.key, row: r, col: 1 })))}`;
  const colWords = (n: readonly number[]) =>
    `${n.length === 1 ? "column" : "columns"} ${AND.format(n.map(columnLetters))} deleted`;
  return [
    ...(rows.length === 0 ? [] : [rowWords(rows)]),
    ...(cols.length === 0 ? [] : [colWords(cols)]),
  ];
}

/** Each base formula whose text the turn's ops rewrote and nobody set; a fill's rows as their column, once. */
function cellsRewritten(view: SheetView, d: SheetDiff): SheetCard["rewritten"][number][] {
  const draft = view.state.model;
  const history = coordinatesOf(view);
  const set = new Set(d.cells.filter((c) => c.why === "set").map((c) => keyOf(c.at)));
  const grown = new Set(d.widened.map((w) => w.at));
  // A rename's answer names each formula it rewrote; a line op's names a fill once, by its column (structure.ts).
  const tabs = d.structure.some((x) => x.op.op === "rename_sheet" || x.op.op === "delete_sheet");
  const fill = (at: CellAt): boolean => !tabs && isFillRow(draft, at);
  const out: SheetCard["rewritten"][number][] = [];
  for (const s of view.base.model.sheets)
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) {
        // A shared follower holds no text of its own: the write answers name its master, or its column's fill.
        const was = c.formula?.storage === "shared_follower" ? null : formulaOf(c);
        const m = was === null ? null : mapForward(c.at, 0 as DraftRev, view.draft, history);
        if (m === null || !m.ok || set.has(keyOf(m.at))) continue;
        const now = formulaOf(cellAt(draft, m.at));
        const at = addressOf(draft, m.at);
        if (now === null || now === was || grown.has(at) || fill(m.at)) continue;
        out.push({ at, ...placeOf(draft, m.at), now, where: whereOf(draft, m.at) });
      }
  const fills = (tabs ? [] : fillsChanged(view.base.model, draft, null)).map((f) => ({
    at: f.at,
    label: null,
    header: null,
    now: f.now,
    where: null,
  }));
  return [...out, ...fills];
}

/** Each defined name whose formula the turn's ops rewrote: "name CostShare =Inputs!$B$8". */
function namesRewritten(base: WorkbookModel, draft: WorkbookModel): string[] {
  return draft.names.flatMap((n) => {
    const was = base.names.find((x) => x.name === n.name && x.scope === n.scope);
    return n.builtin !== null || was === undefined || was.formula === n.formula
      ? []
      : [`name ${n.name} =${n.formula}`];
  });
}

type Rule = { readonly at: readonly RangeAt[]; readonly type?: string };
const ruleName = (kind: "conditional" | "validations", r: Rule): string =>
  kind === "conditional" ? "the highlight" : r.type === "list" ? "the dropdown" : "the input rule";

/** One sheet's highlights or dropdowns: each the deleted lines took, and each that moved or grew with the lines. */
function rulesOf(
  view: SheetView,
  s: SheetModel,
  t: SheetModel,
  kind: "conditional" | "validations",
  out: { followed: string[]; grownRules: string[]; removed: string[] },
): void {
  const history = coordinatesOf(view);
  const on = quoteSheet(t.name);
  const mapped = (r: Rule) =>
    r.at.flatMap((a) => {
      const m = mapRangeForward(a, 0 as DraftRev, view.draft, history);
      return m.ok ? [m.range] : [];
    });
  const kept = (s[kind] as readonly Rule[]).filter((r) => mapped(r).length > 0);
  for (const r of s[kind] as readonly Rule[])
    if (!kept.includes(r)) out.removed.push(`${ruleName(kind, r)} on ${on}!${areas(r.at)}`);
  const now = t[kind] as readonly Rule[];
  if (now.length !== kept.length) return;
  kept.forEach((r, i) => {
    const n = now[i];
    if (n === undefined || areas(n.at) === areas(r.at)) return;
    const line = `${ruleName(kind, r)} on ${on}!${areas(r.at)}, now ${areas(n.at)}`;
    if (cellsIn(n.at) > cellsIn(mapped(r))) out.grownRules.push(line);
    else out.followed.push(line);
  });
}

/** The note or thread on each cell a deleted line took, with its text. */
function notesRemoved(view: SheetView, s: SheetModel): string[] {
  const history = coordinatesOf(view);
  return s.notes.flatMap((n) => {
    if (mapForward(n.at, 0 as DraftRev, view.draft, history).ok) return [];
    const what = n.threaded ? "the comment" : "the note";
    const text = n.text.replace(/\s+/gu, " ").trim();
    const at = addressOf(view.base.model, n.at);
    return [`${what} on ${at}${text === "" ? "" : ` "${short(text)}"`}`];
  });
}

/** Each chart whose ranges the turn's ops rewrote, by its title: "the chart "Net by year" now reads Calc!A10". */
function chartsFollowed(base: WorkbookModel, draft: WorkbookModel): string[] {
  const before = new Map(base.kept.map((k) => [k.part, JSON.stringify(k.reads)]));
  const title = (part: string): string => {
    const c = draft.sheets.flatMap((s) => s.charts).find((x) => x.part === part);
    return c?.title === null || c?.title === undefined ? "with no title" : `"${c.title}"`;
  };
  const name = (key: SheetModel["key"]): string =>
    quoteSheet(draft.sheets.find((s) => s.key === key)?.name ?? "");
  return draft.kept.flatMap((k) =>
    k.kind !== "chart" || !before.has(k.part) || before.get(k.part) === JSON.stringify(k.reads)
      ? []
      : [
          `the chart ${title(k.part)} now reads ${k.reads.map((r) => `${name(r.sheet)}!${formatA1(r.range, null)}`).join(", ")}`,
        ],
  );
}

export function followedOf(view: SheetView, d: SheetDiff): Followed {
  const base = view.base.model;
  const draft = view.state.model;
  const out: { followed: string[]; grownRules: string[]; removed: string[] } = {
    followed: namesRewritten(base, draft),
    grownRules: [],
    removed: [],
  };
  for (const s of base.sheets) {
    const t = draft.sheets.find((x) => x.key === s.key);
    if (t === undefined) continue;
    rulesOf(view, s, t, "conditional", out);
    rulesOf(view, s, t, "validations", out);
    out.removed.push(...notesRemoved(view, s));
  }
  out.followed.push(...chartsFollowed(base, draft));
  return { rewritten: cellsRewritten(view, d), ...out };
}
