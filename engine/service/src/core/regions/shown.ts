// A cell as a person sees it: its value under its number format, its stored value as X-B prints it, its formula, its
// format and class, the merge it anchors, the names that point at it alone, and its flags. A code renderNumber does
// not draw shows the raw value with "format not rendered".
import type { ShownCell } from "@agentic-office/contracts";
import { readsAsLiteral, TEXT_FLAG } from "@agentic-office/contracts/sheet-view";
import { formatA1, type StyleClassId, type XfIndex } from "@agentic-office/types";
import type { CellModel, SheetModel, WorkbookModel } from "../sml/model.ts";
import type { Habits } from "../sml/habits.ts";
import { renderNumber } from "../sml/numfmt.ts";
import { valueOf } from "./grid.ts";

export const NOT_COMPUTED = "not computed here";
export const NOT_RENDERED = "format not rendered";

/** The stored value as X-B prints it: a whole number as stored, else four decimals with trailing zeros dropped. */
export function rawText(n: number): string {
  if (Number.isInteger(n) || (Math.abs(n) < 1e-4 && n !== 0) || Math.abs(n) >= 1e15)
    return String(n);
  return n.toFixed(4).replace(/0+$/u, "").replace(/\.$/u, "");
}

/** The built-in number formats that are the short date of the system Excel runs on, 22 with a time. */
const [SHORT_DATE, SHORT_DATE_TIME] = [14, 22];
/** A code that stands for the system's own long date or time, whatever is written after the tag. */
const LONG = /\[\$-(?:x-sys)?(F800|F400)[^\]]*\][^;]*/iu;

/** The code a cell shows its number by in the country of `habits`. */
function codeIn(numFmtId: number | undefined, code: string, habits: Habits): string {
  if (numFmtId === SHORT_DATE) return habits.shortDate;
  if (numFmtId === SHORT_DATE_TIME) return `${habits.shortDate} ${habits.shortTime}`;
  return code.replace(LONG, (_, which: string) => (which.toUpperCase() === "F800" ? habits.longDate : habits.longTime));
}

export interface ShowContext {
  readonly model: WorkbookModel;
  readonly sheet: SheetModel;
  /** Formula cells whose value the engine did not compute, as A1 addresses on this sheet. */
  readonly untrusted: ReadonlySet<string>;
}

/** `habits`: those of the country whose Excel shows it; left out, those of the United States, with what hangs on the system not drawn. */
export function shownText(
  c: CellModel,
  model: WorkbookModel,
  habits?: Habits,
): { shown: string; rendered: boolean } {
  const v = valueOf(c);
  if (v === null) return { shown: "", rendered: true };
  const xf = model.styles.xf(c.xf);
  const code = habits === undefined ? (xf?.code ?? "General") : codeIn(xf?.numFmtId, xf?.code ?? "General", habits);
  const r = renderNumber(v, code, model.date1904, habits);
  if (v.kind !== "number") return { shown: "shown" in r ? r.shown : v.kind === "text" ? v.s : "", rendered: true };
  return "shown" in r
    ? { shown: r.shown, rendered: true }
    : { shown: rawText(v.n), rendered: false };
}

function rawOf(c: CellModel): string {
  const v = valueOf(c);
  if (v === null) return "";
  if (v.kind === "number") return rawText(v.n);
  if (v.kind === "text") return v.s;
  return v.kind === "bool" ? (v.b ? "TRUE" : "FALSE") : v.e;
}

const names = new WeakMap<WorkbookModel, Map<string, string[]>>();
/** Defined names that refer to one cell alone, by "sheet,row,col". */
function cellNames(model: WorkbookModel): Map<string, string[]> {
  let m = names.get(model);
  if (m !== undefined) return m;
  m = new Map();
  for (const n of model.names) {
    const ref = n.refs[0];
    if (n.refs.length !== 1 || n.builtin !== null || ref?.kind !== "cell" || ref.sheet === null)
      continue;
    const key = `${String(ref.sheet)},${ref.range.top},${ref.range.left}`;
    m.set(key, [...(m.get(key) ?? []), n.name]);
  }
  names.set(model, m);
  return m;
}

export function shownCell(c: CellModel, ctx: ShowContext): ShownCell {
  const at = formatA1({ top: c.at.row, left: c.at.col, bottom: c.at.row, right: c.at.col }, null);
  const { shown, rendered } = shownText(c, ctx.model);
  const raw = rawOf(c);
  const merge = ctx.sheet.merges.find((m) => m.top === c.at.row && m.left === c.at.col);
  const flags: string[] = [];
  if (c.input.kind !== "formula" && valueOf(c)?.kind === "text" && readsAsLiteral(raw))
    flags.push(TEXT_FLAG);
  if (c.input.kind === "formula" && ctx.untrusted.has(at)) flags.push(NOT_COMPUTED);
  if (!rendered) flags.push(NOT_RENDERED);
  return {
    at,
    shown,
    raw,
    formula: c.input.kind === "formula" ? c.input.text : null,
    numberFormat: ctx.model.styles.xf(c.xf)?.code ?? "General",
    style: ctx.model.styles.classOf(c.xf)?.id ?? ("S1" as StyleClassId),
    merge: merge === undefined ? null : formatA1(merge, null),
    names: cellNames(ctx.model).get(`${String(ctx.sheet.key)},${c.at.row},${c.at.col}`) ?? [],
    flags,
  };
}

/** The class of xf 0, which a cell outside a region carries unnamed. */
export function defaultClass(model: WorkbookModel): StyleClassId {
  return model.styles.classOf(0 as XfIndex)?.id ?? ("S1" as StyleClassId);
}
