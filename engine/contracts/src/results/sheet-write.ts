// A workbook write's result as the model reads it: the outcome on the first line and again on the last; each cell
// with its row's label and its column's header, before and after; each structural op in the person's words with every
// reference it rewrote; the recalculated values; new errors and cells not computed; what is proven unchanged; the
// ledger. Under a tight budget the proven-unchanged line goes first, then notes, then the recalculated values past
// the first five, and never the outcome, an address, a new error or the ledger.
import { columnNumber, quoteSheet } from "@agentic-office/types";
import type { CallRenderer, ToolName } from "@agentic-office/tools";
import type { Refused } from "../receipt.ts";
import { printPagesText } from "../sheet/print-pages.ts";
import type { ShownCell } from "../sheet/projection.ts";
import type { SheetApplied, StructureFact } from "../sheet/receipt.ts";
import { sheetNoteText } from "../sheet/receipt-notes.ts";
import { readsAsLiteral } from "../sheet-view/cells.ts";
import { seriesText } from "../sheet-view/sheets.ts";
import { plural } from "../view/lines.ts";
import { renderSheetRefusal, sheetTurnLine } from "./sheet-refusal.ts";
import { drop, fit, keep, type Line } from "./text.ts";

const AND = new Intl.ListFormat("en", { type: "conjunction" });
type Cell = SheetApplied["cells"][number];

/** A cell's content as a receipt shows it: its value as shown, text in quotes, a formula before its value. */
export function contentText(c: ShownCell): string {
  if (c.formula !== null) {
    const v =
      c.shown === "" ? '""' : readsAsLiteral(c.raw) || c.raw === "" ? c.shown : `"${c.shown}"`;
    return `${c.formula} ${v}`;
  }
  if (c.shown === "" && c.raw === "") return "empty";
  return readsAsLiteral(c.raw) ? c.shown : `"${c.shown}"`;
}

const bare = (at: string): string => at.slice(at.lastIndexOf("!") + 1);
const sheetOfAt = (at: string): string =>
  at.includes("!") ? at.slice(0, at.lastIndexOf("!")) : "";

/** ' (harbor", column D "FY27 request")': a cell's row and column as a person names them. */
export function placeText(
  a: { readonly label: string | null; readonly header: string | null } | undefined,
  at: string,
): string {
  const cell = /^([A-Z]+)(\d+)$/u.exec(bare(at));
  if (cell === null) return "";
  const row =
    a?.label === null || a?.label === undefined ? `row ${cell[2]}` : `row ${cell[2]} "${a.label}"`;
  const col =
    a?.header === null || a?.header === undefined
      ? `column ${cell[1]}`
      : `column ${cell[1]} "${a.header}"`;
  return ` (${row}, ${col})`;
}

/** "class S3 → S10 (bold, italic)": a class that is not its column's own says what it looks like, once a result. */
function cellLine(r: SheetApplied, c: Cell, described: Set<string>): Line {
  const asked = r.asked.find((a) => a.landed === c.at);
  const looks = c.looks === undefined || described.has(c.after.style) ? "" : ` (${c.looks})`;
  described.add(c.after.style);
  const style =
    c.before.style === c.after.style
      ? `class ${c.after.style}${looks} kept`
      : `class ${c.before.style} → ${c.after.style}${looks}`;
  return keep(
    `${c.at}${placeText(asked, c.at)}: ${contentText(c.before)} → ${contentText(c.after)} · ${style}`,
  );
}

const CELLS_LISTED = 20;

function cellLines(r: SheetApplied, structural: ReadonlySet<number>): Line[] {
  const own = r.cells.filter((c) => !structural.has(c.op));
  const described = new Set<string>();
  const listed = own.slice(0, CELLS_LISTED).map((c) => cellLine(r, c, described));
  return own.length > CELLS_LISTED
    ? [...listed, keep(`and ${own.length - CELLS_LISTED} more cells`)]
    : listed;
}

/** "4 in the total row (C213 =SUM(C5:C212) and 3 more) · H2 =COUNTA(B5:B212) · conditional format F5:F212". */
function rewrittenText(s: StructureFact): string {
  const entry = (x: StructureFact["rewrites"][number]): string =>
    x.now === "" ? x.at : `${x.at} ${x.now}`;
  const grouped = new Map<string, StructureFact["rewrites"][number][]>();
  for (const x of s.rewrites)
    if (x.where !== null) grouped.set(x.where, [...(grouped.get(x.where) ?? []), x]);
  const groups = [...grouped].map(([where, xs]) => {
    const [first, ...more] = xs;
    if (first === undefined) return "";
    return more.length === 0
      ? entry(first)
      : `${xs.length} in ${where} (${entry(first)} and ${more.length} more)`;
  });
  const singles = s.rewrites.filter((x) => x.where === null).map(entry);
  const all = [...groups, ...singles].filter((t) => t !== "");
  return all.length === 0 ? "none" : all.join(" · ");
}

function structureLines(r: SheetApplied, s: StructureFact): Line[] {
  const own = r.cells.filter((c) => c.op === s.op);
  const written = own
    .filter((c) => c.how === "written")
    .map((c) => `${bare(c.at)} ${contentText(c.after)}`);
  const filled = own
    .filter((c) => c.how === "filled")
    .map((c) => `${bare(c.at)} ${contentText(c.after)}`);
  const payload = [...written, ...s.facts];
  return [
    keep(s.what),
    ...(payload.length === 0 ? [] : [keep(`  ${payload.join(" · ")}`)]),
    ...(filled.length === 0 ? [] : [keep(`  filled from their columns: ${filled.join(" · ")}`)]),
    ...(s.moved === "no cell moved" ? [] : [keep(`moved: ${s.moved}`)]),
    keep(`references rewritten: ${rewrittenText(s)}`),
    ...(s.widened.length === 0
      ? []
      : [
          keep(
            `grown to cover the new lines: ${s.widened.map((w) => `${bare(w.at)} ${w.to}`).join(" · ")}`,
          ),
        ]),
    ...(s.removed.length === 0 ? [] : [keep(`removed with the lines: ${AND.format(s.removed)}`)]),
  ];
}

function recalcLines(r: SheetApplied, home: string): Line[] {
  const f = r.recalc;
  const local = (at: string): string => (sheetOfAt(at) === home ? bare(at) : at);
  if (!f.ran)
    return [
      keep(
        `recalculated: not run (${f.why.replaceAll("_", " ")}): ${plural(f.blanked, "value")} left for Excel to compute when it opens the file`,
      ),
    ];
  const head =
    f.changed === 0
      ? "recalculated: no other cell changed"
      : `recalculated: ${plural(f.changed, "cell")} changed`;
  const top = f.top.map((t) => `${local(t.at)}${placeText(t, t.at)} ${t.before} → ${t.after}`);
  const more = f.changed > f.top.length ? [`and ${f.changed - f.top.length} more`] : [];
  const errors =
    f.newErrors.length === 0
      ? "none"
      : [
          ...f.newErrors.slice(0, CELLS_LISTED).map((e) => `${local(e.at)} ${e.error} (${e.formula})`),
          ...(f.newErrors.length > CELLS_LISTED ? [`and ${f.newErrors.length - CELLS_LISTED} more`] : []),
        ].join(" · ");
  const blank =
    f.notComputed.length === 0
      ? "none"
      : f.notComputed.map((n) => `${local(n.at)} (${n.detail})`).join(" · ");
  return [
    keep([head, ...top, ...more].join(" · ")),
    keep(
      `new errors: ${errors} · not computed: ${blank}${f.notComputed.length === 0 ? "" : ", each value left for Excel to compute when it opens the file"}`,
    ),
  ];
}

/** "Weekly column C 8.43 → 11 (fit)": a width the batch changed, and the cells that still show ### at it. */
function widthText(w: Extract<SheetApplied["layout"][number], { fact: "width" }>): string {
  const cols = `${w.cols.includes(":") ? "columns" : "column"} ${w.cols}`;
  const fit = w.why === "fit" ? " (fit)" : "";
  const left = w.hashes > 0 ? `, ${plural(w.hashes, "cell")} still show ###` : "";
  return `${w.sheet} ${cols} ${w.from} → ${w.to}${fit}${left}`;
}

/**
 * "print set-up: Weekly row 1 repeats atop every printed page · one page wide · landscape · prints about 1 page...".
 */
function printText(f: Extract<SheetApplied["layout"][number], { fact: "print" }>): string {
  const many = f.rows?.includes(":") === true;
  const rows =
    f.rows === null
      ? "no row repeats atop its printed pages"
      : `${many ? "rows" : "row"} ${f.rows} ${many ? "repeat" : "repeats"} atop every printed page`;
  const wide = f.fitWidth ? "one page wide" : "as wide as its columns";
  const set =
    f.set === "default"
      ? " (the default for a sheet filled from nothing; send print to change it)"
      : "";
  return `print set-up${set}: ${f.sheet} ${rows} · ${wide} · ${f.landscape ? "landscape" : "portrait"} · ${printPagesText(f.pages)}${f.off === undefined ? "" : ` · no longer set: ${f.off.join(", ")}`}`;
}

/** The widths the call set, the columns widened so no value shows ###, and the panes frozen or unfrozen. */
function layoutLines(r: SheetApplied): Line[] {
  const widths = r.layout.flatMap((f) => (f.fact === "width" ? [f] : []));
  const set = widths.filter((w) => w.why === "set" || w.why === "fit").map(widthText);
  const shown = widths.filter((w) => w.why === "shown").map(widthText);
  const text = widths.filter((w) => w.why === "text").map(widthText);
  const heights = r.layout.flatMap((f) =>
    f.fact === "height"
      ? [
          `${f.sheet} ${f.rows.length === 1 ? "row" : "rows"} ${f.rows.join(", ")} ${f.from ?? "default"} → ${f.to}`,
        ]
      : [],
  );
  const panes = r.layout.flatMap((f) => {
    if (f.fact === "print") return [printText(f)];
    if (f.fact === "table")
      return [
        f.grown !== undefined
          ? `table "${f.name}" grown from ${f.sheet} ${f.grown} to ${f.range}`
          : `table "${f.name}" made on ${f.sheet} ${f.range} (${f.style}), with filter buttons on its header row`,
      ];
    if (f.fact !== "frozen") return [];
    if (f.to === null) return [`unfrozen: ${f.sheet} (was frozen ${f.from ?? ""})`];
    return [`frozen: ${f.sheet} ${f.to}${f.from === null ? "" : ` (was ${f.from})`}`];
  });
  return [
    ...(set.length === 0 ? [] : [keep(`column widths: ${set.join(" · ")}`)]),
    ...(shown.length === 0 ? [] : [keep(`widened so no value shows ###: ${shown.join(" · ")}`)]),
    ...(text.length === 0
      ? []
      : [keep(`widened so no text is cut off by the next cell: ${text.join(" · ")}`)]),
    ...(heights.length === 0
      ? []
      : [keep(`rows made taller so wrapped text shows whole: ${heights.join(" · ")}`)]),
    ...panes.map((p) => keep(p)),
  ];
}

/** "a reader sees: axis titles "Depot" and "Deliveries" · values as #,##0 · Riverside, Glenhurst, Southmere first of 6". */
function seesText(s: NonNullable<SheetApplied["charts"][number]["sees"]>): string {
  const quoted = (t: string | null): string => (t === null ? "none" : `"${t}"`);
  const out = [
    ...(s.axes === null
      ? []
      : [`axis titles: categories ${quoted(s.axes.categories)}, values ${quoted(s.axes.values)}`]),
    ...(s.valuesAs === null ? [] : [`values as ${s.valuesAs}`]),
    ...(s.first.length === 0
      ? []
      : [`${s.first.join(", ")} first of ${s.categories}, in the cells' order`]),
    ...(s.below === 0
      ? []
      : [
          `${plural(s.below, "value")} below zero, drawn below the axis${s.labelsLow ? " with the category labels at the bottom" : ""}`,
        ]),
  ];
  return `a reader sees: ${out.join(" · ")}`;
}

/** "note added on Assumptions!B4: "Assumes 3% churn"": each note the batch wrote. */
function noteLines(r: SheetApplied): Line[] {
  return (r.cellNotes ?? []).map((n) =>
    keep(
      `note ${n.did} on ${quoteSheet(n.sheet)}!${n.at}${n.text === null ? "" : `: "${n.text}"`}`,
    ),
  );
}

/** "chart 2 on Summary added: column "Q3 deliveries" at J3:Q17 · series 1...": each chart the batch changed. */
function chartLines(r: SheetApplied): Line[] {
  return r.charts.flatMap((c) => {
    const pages = c.across === undefined ? "" : `, printed across pages ${c.across.join(" and ")}`;
    const from = c.from === undefined ? "" : `, moved from ${c.from}`;
    const what = `${c.kind ?? "chart"} "${c.title ?? "untitled"}"${c.at === null ? "" : ` at ${c.at}${from}${pages}`}`;
    const series = c.did === "deleted" ? [] : c.series.map(seriesText);
    const answer = [
      ...(c.marked === undefined
        ? []
        : [`${c.marked.join(", ")} in colour, the other categories grey`]),
      ...(c.labels === true ? ["each point labelled with its value"] : []),
    ];
    const line = keep(
      [`chart ${c.chart} on ${c.sheet} ${c.did}: ${what}`, ...series, ...answer].join(" · "),
    );
    return c.sees === undefined ? [line] : [line, keep(seesText(c.sees))];
  });
}

const NAMED = { charts: "the chart", styles: "styles", names: "names", notes: "notes" } as const;

/** "sheet Rates, the chart, styles, names, and 9 other parts of the file". */
function unchangedLine(r: SheetApplied): Line[] {
  const kept = r.surfaces.filter((s) => s.state === "proven_unchanged");
  if (kept.length === 0) return [];
  const sheets = kept.flatMap((s) => ("sheet" in s.surface ? [`sheet ${s.surface.sheet}`] : []));
  const named = (["charts", "styles", "names", "notes"] as const).filter((n) =>
    kept.some((s) => "named" in s.surface && s.surface.named === n),
  );
  const others = kept.filter((s) => "part" in s.surface).length;
  const parts = [
    ...sheets,
    ...named.map((n) => NAMED[n]),
    ...(others === 0 ? [] : [`${plural(others, "other part")} of the file`]),
  ];
  return [drop(`proven unchanged: ${AND.format(parts)}`, 1)];
}

const lineNumber = (x: string): number => (/^\d+$/u.test(x) ? Number(x) : columnNumber(x));
const SPAN = / (rows?|columns?) (\S+?)(?: to (\S+?))? (inserted|deleted)/u;

/** How many lines a structural op's `what` names: "row 187" is 1, "rows 160 to 161" is 2. */
function lineSpan(what: string): number {
  const m = SPAN.exec(what);
  return m === null || m[3] === undefined ? 1 : lineNumber(m[3]) - lineNumber(m[2] ?? "") + 1;
}

/** "rows at and below 187 moved down 1", from each structural op's moved fact (core/refs/structure.ts). */
function movedEnd(r: SheetApplied): string | null {
  const parts = r.structure.flatMap((s) => {
    const m =
      /^(rows|columns) (\S+) to \S+ are now (\S+) to/u.exec(s.moved) ??
      /^(row|column) (\S+) is now ([A-Z]+|\d+)/u.exec(s.moved);
    if (m === null) return [];
    const [from, now] = [m[2] ?? "", m[3] ?? ""];
    const delta = lineNumber(now) - lineNumber(from);
    const rows = m[1]?.startsWith("row") === true;
    const where = rows ? "below" : "right of";
    const dir = delta > 0 ? (rows ? "down" : "right") : rows ? "up" : "left";
    const lines = rows ? "rows" : "columns";
    return [`${lines} at and ${where} ${delta > 0 ? from : now} moved ${dir} ${Math.abs(delta)}`];
  });
  return parts.length === 0 ? null : parts.join("; ");
}

function countText(r: SheetApplied, tool: ToolName): string {
  if (tool === "doc.revert") return plural(r.asked.length, "op") + " reverted";
  const s = r.structure[0];
  if (s !== undefined && (tool === "sheet.insert" || tool === "sheet.delete")) {
    const axis = SPAN.exec(s.what)?.[1]?.startsWith("row") === true ? "row" : "column";
    return plural(
      r.structure.reduce((n, x) => n + lineSpan(x.what), 0),
      axis,
    );
  }
  if (tool === "sheet.tabs") return plural(r.asked.length, "sheet operation");
  if (tool === "sheet.chart") return plural(r.charts.length, "chart");
  const cells = r.cells.filter((c) => c.how === "written" || c.how === "filled").length;
  return cells === 0 && r.layout.length > 0
    ? plural(r.layout.length, "layout change")
    : plural(cells, "cell");
}

function appliedLines(r: SheetApplied, tool: ToolName): Line[] {
  const first = r.replayed
    ? `APPLIED ${tool} · replayed: this exact call was already applied as op ${r.asked[0]?.op ?? "?"}. Nothing new was written · draft ${r.draft.after}`
    : `APPLIED ${tool} · ${countText(r, tool)} · draft ${r.draft.before} → ${r.draft.after} · kept at once`;
  const structural = new Set<number>(r.structure.map((s) => s.op));
  const firstTop = r.recalc.ran ? r.recalc.top[0]?.at : undefined;
  const home = sheetOfAt(r.cells[0]?.at ?? firstTop ?? "");
  const moved = movedEnd(r);
  const end =
    moved === null
      ? `END applied · draft ${r.draft.after} · use base ${r.draft.after} for your next write`
      : `END applied · draft ${r.draft.after} · ${moved} · use base ${r.draft.after} and the new addresses`;
  return [
    keep(first),
    ...cellLines(r, structural),
    ...r.structure.flatMap((s) => structureLines(r, s)),
    ...layoutLines(r),
    ...chartLines(r),
    ...noteLines(r),
    ...(tool === "doc.revert"
      ? r.asked.map((a) => keep(`reverted: op ${a.op}, ${a.kind.replaceAll("_", " ")}`))
      : []),
    ...recalcLines(r, home),
    ...[...new Set(r.notes.map(sheetNoteText))].map((n) => drop(n, 2)),
    ...(r.structure.length === 0 ? unchangedLine(r) : []),
    keep(sheetTurnLine(r.turn)),
    keep(end),
  ];
}

export function renderSheetWriteResult(
  result: SheetApplied | Refused,
  tool: ToolName,
  budgetChars: number,
  render: CallRenderer,
): string {
  return result.outcome === "applied"
    ? fit(appliedLines(result, tool), budgetChars)
    : renderSheetRefusal(result, tool, budgetChars, render);
}
