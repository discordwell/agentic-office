// Drop-down lists and entry rules that a script wrote and that offer or take the wrong things: a list whose cells move
// down with each row it stands in, as they were typed without `$`, one that offers its own heading or stops short of its
// last word, a day typed bare, which is a sum, and a formula that speaks of the row above.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { relativeForm, translateFormula } from "@agentic-office/service/core/formula";
import { isFilled, listRange } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, Validation, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, quoteSheet } from "@agentic-office/types";
import { bareDayIn } from "./book-colours-amiss.ts";
import type { BookLook } from "./parts.ts";

type Said = Pick<Finding, "seen" | "fix"> & { readonly why: string };
/** Choices from which on cells are a list, the most letters of one, and the choices named one by one. */
const [FEW, LONG, NAMED] = [2, 40, 3];
/** The most cells of a list that are looked at, and the most under it. */
const [CELLS, UNDER] = [500, 50];
const LOOSE = /^=?(?<sheet>.+!)?\$?(?<left>[A-Z]{1,3})(?<top>\d+):\$?(?<right>[A-Z]{1,3})(?<bottom>\d+)$/iu;

/** `Lists!A2:A5` for C2:C40: C3 offers A3:A6, and C6 nothing. Choices that stand side by side in the row itself are its own. */
function movesAlong(v: Validation): Said | null {
  const [range] = v.at;
  const { sheet = "", left = "", top = "", right = "", bottom = "" } = LOOSE.exec(v.formula1.trim())?.groups ?? {};
  if (v.type !== "list" || range === undefined || range.bottom === range.top || left === "") return null;
  if (sheet === "" && top === bottom && Number(top) === range.top) return null;
  const by = (n: number): string => `${left}${Number(top) + n}:${right}${Number(bottom) + n}`;
  return {
    why: "along",
    seen: `the cells of its choices, ${sheet}${by(0)}, are typed without \`$\` and move down with each row: ${columnLetters(range.left)}${range.top + 1} offers ${sheet}${by(1)}, and so on down`,
    fix: `Write \`${sheet}$${left}$${top}:$${right}$${bottom}\``,
  };
}

const wordOf = (c: CellModel | undefined): string | null => (c?.input.kind === "text" && c.formula === null && c.input.s.trim() !== "" ? c.input.s.trim() : null);
const bare = (w: string): string => w.toLowerCase().replace(/s$/u, "");
const isBold = (model: WorkbookModel, c: CellModel | undefined): boolean => c !== undefined && model.styles.classOf(c.xf)?.font.bold === true;

/** A list that begins with the heading over its choices, or ends before the last of them. */
function wrongCells(model: WorkbookModel, host: SheetModel, v: Validation, others: readonly { readonly host: SheetModel; readonly v: Validation }[]): Said | null {
  const read = v.type === "list" && v.listValues === null && v.formula1.includes(":") ? listRange(model, host, v.formula1) : null;
  const sheet = read === null ? undefined : read.sheet === null ? host : model.sheets.find((s) => s.key === read.sheet);
  if (read === null || sheet === undefined || read.range.left !== read.range.right) return null;
  const { top, bottom, left: col } = read.range;
  const at = (r: number): CellModel | undefined => sheet.cells.get(r, col);
  const [on, letters] = [sheet === host ? "" : `${quoteSheet(sheet.name)}!`, columnLetters(col)];
  const words = Array.from({ length: Math.min(bottom - top + 1, CELLS) }, (_, k) => wordOf(at(top + k)));
  const [first] = words;
  if (first == null || words.filter((w) => w !== null).length < FEW) return null;
  // The heading of the column that the list serves, "State" beside "States", says so as well as bold letters do.
  const [served] = v.at;
  const own = served === undefined ? null : wordOf(host.cells.get(served.top - 1, served.left));
  const isHead = own !== null && bare(own) === bare(first) && !words.slice(1).includes(first);
  const isBoldAlone = isBold(model, at(top)) && !words.slice(1).some((_, k) => isBold(model, at(top + 1 + k)));
  // Under a heading of its own, "Paid" may well be the first choice of the column "Paid".
  if (words.length > FEW && (isBoldAlone ? isHead || top === 1 : isHead && wordOf(at(top - 1)) === null))
    return { why: "heading", seen: `it offers "${first}", the heading over its choices in ${on}${letters}${top}, as one of them`, fix: `Begin it at ${on}$${letters}$${top + 1}` };
  if (words.some((w) => w === null)) return null;
  const isMore = (r: number): boolean => { const w = wordOf(at(r)); return w !== null && w.length < LONG && !/[.:]$/u.test(w) && at(r)?.xf === at(bottom)?.xf; };
  let last = bottom;
  while (last - bottom < UNDER && isMore(last + 1)) last++;
  const under = at(last + 1);
  if (last === bottom || (under !== undefined && isFilled(under))) return null;
  // Cells under them that another list reads are the choices of that one.
  if (others.some((o) => { const r = o.v === v || o.v.type !== "list" ? null : listRange(model, o.host, o.v.formula1); return r !== null && (r.sheet ?? o.host.key) === sheet.key && r.range.left === col && r.range.top <= last && r.range.bottom > bottom; })) return null;
  const left = Array.from({ length: last - bottom }, (_, k) => `"${wordOf(at(bottom + 1 + k)) ?? ""}"`);
  const named = left.length > NAMED ? `${left.slice(0, NAMED).join(", ")} and ${left.length - NAMED} more` : left.join(" and ");
  return { why: "short", seen: `it leaves out ${named}, which stand${left.length === 1 ? "s" : ""} right under its choices in ${on}${letters}${bottom + 1}`, fix: `End it at ${on}$${letters}$${last}, unless the list is to stop there` };
}

/** `A1<>""`, `LEN(A1)>0` and `NOT(ISBLANK(A1))`: asked of the row above, so that none stays empty. */
const IS_FILLED = /^\s*(?:\$?[A-Z]{1,3}\d+\s*<>\s*""|LEN\((?:TRIM\()?\$?[A-Z]{1,3}\d+\)?\)\s*>\s*0|NOT\(ISBLANK\(\$?[A-Z]{1,3}\d+\)\))\s*$/iu;

/** `ISNUMBER(E1)` for E2:E40, which asks each row about the one above it. */
function rowAbove(v: Validation): Said | null {
  const [range] = v.at;
  if (v.type !== "custom" || range === undefined || range.bottom - range.top < FEW) return null;
  const formula = v.formula1.replace(/^=/u, "");
  if (IS_FILLED.test(formula)) return null;
  const relative = (relativeForm(formula, { row: range.top, col: range.left }) ?? "").replace(/"[^"]*"/gu, "");
  const rows = [...relative.matchAll(/(?<![\p{L}\p{N}_.])R(\[-?\d+\]|(?=C))/gu)].map((m) => m[1] ?? "");
  if (rows.length === 0 || rows.some((r) => r !== "[-1]")) return null;
  return {
    why: "row",
    seen: `its formula, \`${formula}\`, is read for row ${range.top}, the first of its cells, so each entry is judged by the row above it`,
    fix: `Write \`${translateFormula(formula, { row: 1, col: 1 }, { row: 2, col: 1 })?.text ?? ""}\``,
  };
}

const bareDay = (v: Validation): Said | null => (v.type === "date" || v.type === "custom" ? bareDayIn([v.formula1, v.formula2 ?? ""]) : null);

export function choicesAmiss({ was, now }: BookLook): Finding[] {
  const names = was === null ? null : sheetsNow(was.model, now.model);
  const had = new Set(was === null ? [] : was.model.sheets.flatMap((s) => s.validations.map((v) => `${names?.get(s)?.name ?? s.name} ${v.type} ${v.formula1}`)));
  const all = now.model.sheets.flatMap((host) => host.validations.map((v) => ({ host, v })));
  return all.flatMap(({ host, v }): Finding[] => {
    if (had.has(`${host.name} ${v.type} ${v.formula1}`)) return [];
    const said = movesAlong(v) ?? bareDay(v) ?? rowAbove(v) ?? wrongCells(now.model, host, v, all);
    const place = v.at.map((r) => formatA1(r, null)).join(", ");
    return said === null ? [] : [{ key: `choices amiss ${host.name} ${said.why} ${place}`, at: `sheet "${host.name}", the ${v.type === "list" ? "drop-down list" : "entry rule"} of ${place}`, seen: said.seen, fix: said.fix, rank: 2 }];
  });
}
