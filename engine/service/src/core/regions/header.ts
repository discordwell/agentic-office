// The workbook header of a read: every sheet with its used range, state and layout, the names with what they
// show, the kept parts with what a structural edit does next to them, the hidden facts, the engine's agreement, and
// the classes this result prints, once.
import type { SheetView, StyleClassId, WorkbookHeader } from "@agentic-office/contracts";
import { formatA1, quoteSheet, type XfIndex } from "@agentic-office/types";
import { looksOf } from "../sml/classes.ts";
import type { KeptPart, SheetModel, StyleClass, WorkbookModel } from "../sml/model.ts";
import { regionsOf } from "./regions.ts";
import { defaultClass, shownText } from "./shown.ts";
import { irregular } from "./views.ts";

export interface HeaderInput {
  readonly doc: string;
  readonly file: WorkbookHeader["file"];
  readonly draft: WorkbookHeader["draft"];
  readonly engine: WorkbookHeader["engine"];
  readonly changedSinceBase: WorkbookHeader["changedSinceBase"];
}

/** Kinds that read or block nothing a person edits: listed in no header. */
const QUIET = new Set([
  "theme",
  "doc_props",
  "printer_settings",
  "calc_chain",
  "cell_metadata",
  "comments",
  "vml",
  "threaded_comments",
  "vba",
]);

function layoutOf(sheet: SheetModel, model: WorkbookModel): "regions" | "form" | "irregular" {
  if (sheet.kind !== "worksheet" && sheet.kind !== "macrosheet") return "irregular";
  if (irregular(sheet, model)) return "irregular";
  return regionsOf(sheet, model).some((r) => r.source === "form") ? "form" : "regions";
}

function noteLines(model: WorkbookModel): WorkbookHeader["kept"] {
  return model.sheets.flatMap((s) => {
    if (s.notes.length === 0) return [];
    const cells = s.notes
      .slice(0, 6)
      .map((n) =>
        formatA1({ top: n.at.row, left: n.at.col, bottom: n.at.row, right: n.at.col }, null),
      );
    const more = s.notes.length > 6 ? ` and ${s.notes.length - 6} more` : "";
    const what = s.notes.length === 1 ? "1 note" : `${s.notes.length} notes`;
    return [
      {
        description: `${what} on ${quoteSheet(s.name)}!${cells.join(", ")}${more}`,
        onStructuralEdit: "shifted" as const,
      },
    ];
  });
}

function listedPart(k: KeptPart): boolean {
  if (k.kind === "vml") return k.shifts === "no";
  if (QUIET.has(k.kind)) return false;
  return k.reads.length > 0 || k.occupies.length > 0 || k.scan === "opaque";
}

function names(model: WorkbookModel): WorkbookHeader["names"] {
  return model.names.flatMap((n) => {
    if (n.hidden || n.builtin !== null) return [];
    const ref = n.refs[0];
    const one = n.refs.length === 1 && ref?.kind === "cell" && ref.sheet !== null ? ref : null;
    const sheet = one === null ? undefined : model.sheets.find((s) => s.key === one.sheet);
    const cell = one === null ? undefined : sheet?.cells.get(one.range.top, one.range.left);
    return [
      {
        name: n.name,
        refersTo: n.formula,
        shows: cell === undefined ? null : shownText(cell, model).shown,
      },
    ];
  });
}

type RegionsView = Extract<SheetView, { view: "regions" }>;

/**
 * The classes each style departure a view prints names, on a column line or flagged in a window row: the cell's,
 * and its column's ("S10, column D is S3").
 */
function departingClasses(v: RegionsView, model: WorkbookModel): StyleClassId[] {
  const sheet = model.sheets.find((s) => s.name === v.sheet);
  if (sheet === undefined) return [];
  const lined = new Set(v.regions.filter((r) => r.columns !== null).map((r) => r.range));
  const rows = new Set(v.window?.rows.map((r) => r.row) ?? []);
  return regionsOf(sheet, model).flatMap((r) => {
    const all = lined.has(formatA1(r.range, null));
    return r.columns.flatMap((p) =>
      p.departures.flatMap((d) =>
        d.kind === "style_differs" && (all || rows.has(d.at.row)) ? [d.style, p.style] : [],
      ),
    );
  });
}

/** The classes the views print: each column's, its header's and total's, each departing cell's, and each cell's
 * beside a region that is not the default. */
function printed(
  views: readonly SheetView[],
  fallback: StyleClassId,
  model: WorkbookModel,
): Set<StyleClassId> {
  const out = new Set<StyleClassId>();
  for (const v of views) {
    if (v.view !== "regions") continue;
    for (const r of v.regions) {
      for (const c of r.columns ?? [])
        for (const id of [c.style, c.headerStyle]) if (id !== null) out.add(id);
      if (r.totals?.style != null) out.add(r.totals.style);
    }
    for (const id of departingClasses(v, model)) out.add(id);
    for (const c of [...v.above, ...v.outside, ...v.below, ...v.forms.flatMap((f) => [f.value])])
      if (c.style !== fallback) out.add(c.style);
  }
  return out;
}

/** A named style with what it looks like, "money input ($#,##0, blue font)"; any other class is its looks. */
function shownLabel(c: StyleClass, model: WorkbookModel): string {
  const named = model.styles.xf(c.xfs[0] ?? (0 as XfIndex))?.style ?? null;
  const looks = looksOf({ ...c, code: c.numberFormat.code });
  return named === null || looks.length === 0 ? c.label : `${c.label} (${looks.join(", ")})`;
}

export function workbookHeader(
  model: WorkbookModel,
  input: HeaderInput,
  views: readonly SheetView[],
): WorkbookHeader {
  const fallback = defaultClass(model);
  const used = printed(views, fallback, model);
  const classes = model.styles.classes
    .filter((c) => used.has(c.id))
    .sort((a, b) => Number(a.id.slice(1)) - Number(b.id.slice(1)))
    .map((c) => ({ id: c.id, label: shownLabel(c, model) }));
  return {
    doc: input.doc,
    file: input.file,
    draft: input.draft,
    sheets: model.sheets.map((s) => ({
      name: s.name,
      state: s.state,
      used: s.used === null ? null : formatA1(s.used, null),
      layout: layoutOf(s, model),
    })),
    names: names(model),
    kept: [
      ...model.kept.filter(listedPart).map((k) => ({
        description: k.description,
        onStructuralEdit: k.shifts === "no" ? ("refused" as const) : ("shifted" as const),
      })),
      ...noteLines(model),
    ],
    hidden: model.hidden,
    engine: input.engine,
    classes,
    defaultClass: fallback,
    changedSinceBase: input.changedSinceBase,
  };
}
