// sheet.find as the model reads it: each hit with its region, its row and its column, then its whole row, so a write
// needs no read; formula hits grouped by pattern; the kept parts that read the range; what was not searched; and the
// END line with the exact total. X-A prints a hit's row as a table under the column letters and then its region's
// columns, each with its header and formula; X-B prints the row cell by cell, with no region and no column formulas.
import type { CallRenderer } from "@agentic-office/tools";
import type { FindHit, FindOutput } from "../sheet/find.ts";
import type { SheetViewSwitches } from "../sheet/projection.ts";
import type { FindQuery } from "../tools/sheet-inputs.ts";
import { DATA_NOTICE } from "../view/lines.ts";
import { plainCell, plural } from "./cells.ts";
import { windowRows } from "./table.ts";

const QUERY_WORDS: readonly ((q: FindQuery) => string | null)[] = [
  (q) => (q.text === undefined ? null : `"${q.text}"`),
  (q) => (q.anyText === undefined ? null : `any of ${q.anyText.map((t) => `"${t}"`).join(", ")}`),
  (q) => (q.number === undefined ? null : `the number ${q.number}`),
  (q) => (q.formula === undefined ? null : `formulas holding "${q.formula}"`),
  (q) => (q.error === undefined ? null : q.error === "any" ? "any error" : `the error ${q.error}`),
  (q) => (q.dependents === undefined ? null : `what reads ${q.dependents}`),
  (q) => (q.precedents === undefined ? null : `what ${q.precedents} reads`),
];

function queryText(q: FindQuery): string {
  const kind = QUERY_WORDS.map((f) => f(q)).find((t) => t !== null) ?? "departures";
  return q.matchCase === true ? `${kind} (case matched)` : kind;
}

/** The key FindOutput.columnFormulas files a region's line under: its sheet, "!", and its range. */
export function regionKey(sheet: string, region: string): string {
  return `${sheet}!${region}`;
}

/** A whole column's hit, "Lines!F:F", has no row. */
const WHOLE_COLUMN = /!\$?([A-Z]+):\$?[A-Z]+$/u;

function hitLine(h: FindHit, region: boolean): string {
  const parts = [h.at];
  if (region && h.region !== null) parts.push(`region ${h.region}`);
  const whole = WHOLE_COLUMN.exec(h.at)?.[1];
  if (whole === undefined)
    parts.push(h.label === null ? `row ${h.row.row}` : `row ${h.row.row} "${h.label}"`);
  const col = whole ?? /([A-Z]+)\d+$/u.exec(h.at)?.[1];
  if (col !== undefined)
    parts.push(h.header === null ? `column ${col}` : `column ${col} "${h.header}"`);
  return parts.join(" · ");
}

function regionHitLines(
  f: FindOutput,
  h: FindHit,
  next: FindHit | undefined,
  arm: SheetViewSwitches,
): string[] {
  const out =
    h.row.cells.length === 0
      ? []
      : windowRows({ columns: h.row.cells.map((c) => c.col), rows: [h.row] }, "  ", arm.classes);
  const last = next === undefined || next.region !== h.region || next.sheet !== h.sheet;
  const line =
    h.region === null
      ? undefined
      : f.columnFormulas.find((c) => c.region === regionKey(h.sheet, h.region ?? ""));
  if (last && line !== undefined) out.push(`  columns: ${line.line}`);
  return out;
}

function hitLines(f: FindOutput, shown: number, arm: SheetViewSwitches): string[] {
  const hits = f.hits.slice(0, shown);
  return hits.flatMap((h, k) => {
    const head = hitLine(h, arm.view === "x_a");
    if (arm.view === "x_a") return [head, ...regionHitLines(f, h, hits[k + 1], arm)];
    const at = h.at.slice(h.at.lastIndexOf("!") + 1);
    const row = h.cells.map((c) => plainCell(c, c.at === at)).join(" | ");
    return h.cells.length === 0 ? [head] : [head, `  ${row}`];
  });
}

function firstLine(f: FindOutput): string {
  const scope =
    f.sheets === "every sheet" ? "every sheet, hidden ones included" : `sheet "${f.sheets}"`;
  const found = f.total === 0 ? "no matches" : plural(f.total, "match", "matches");
  return `FIND ${queryText(f.query)} in "${f.doc}" · draft ${f.draft} · ${found} · ${scope}`;
}

/** The matches a result lists: its hits shown, the cells of its formula groups (a precedents query lists ranges),
 * and its kept parts. */
function listed(f: FindOutput, shown: number): number {
  const groups =
    f.query.precedents === undefined ? f.groups.reduce((n, g) => n + g.cells, 0) : f.groups.length;
  return shown + groups + f.kept.length;
}

function endLine(f: FindOutput, shown: number): string {
  const n = listed(f, shown);
  const state =
    n >= f.total
      ? `complete · ${n} of ${f.total}`
      : `not complete: ${n} of ${f.total} shown · narrow with sheet or column, or raise limit`;
  return `END find · ${state} · draft ${f.draft}`;
}

function compose(f: FindOutput, arm: SheetViewSwitches, shown: number): string[] {
  const groups = f.groups.map(
    (g) =>
      `  ${g.range}${g.formula === "" ? "" : ` ${g.formula}`}${g.cells > 1 ? ` (${plural(g.cells, "cell")})` : ""}`,
  );
  return [
    firstLine(f),
    DATA_NOTICE,
    ...hitLines(f, shown, arm),
    ...(groups.length === 0 ? [] : ["formulas, by pattern:", ...groups]),
    ...(f.kept.length === 0 ? [] : [`kept parts that read it: ${f.kept.join(" · ")}`]),
    ...(f.notSearched.length === 0 ? [] : [`not searched: ${f.notSearched.join(", ")}`]),
    endLine(f, shown),
  ];
}

/** Under a tight budget the last hits go first, and the END line says how many were shown. */
export function renderFind(
  f: FindOutput,
  arm: SheetViewSwitches,
  budgetChars: number,
  _r: CallRenderer,
): string {
  let shown = f.hits.length;
  let text = compose(f, arm, shown).join("\n");
  while (shown > 0 && text.length > budgetChars) {
    shown--;
    text = compose(f, arm, shown).join("\n");
  }
  return text;
}
