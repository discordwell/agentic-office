// A structural op as the receipt states it: which lines, after which labelled line, in which region as it is now;
// what moved and where the total row is now; and each reference it rewrote, counted once. A formula cell whose text
// changed counts, but a moved row of a column's fill does not: a fill counts once, and only when its formula,
// written for the first data row, changed. Rule and validation ranges count when their text did.
import { most } from "../../core/extent.ts";
import { later } from "../../core/later.ts";
import type { StructureFact } from "@agentic-office/contracts";
import {
  columnLetters,
  formatA1,
  quoteSheet,
  type CellAt,
  type SheetKey,
} from "@agentic-office/types";
import { rowLabel } from "../../core/regions/find-hits.ts";
import { regionsOf } from "../../core/regions/index.ts";
import { shownFormula } from "../../core/formula/index.ts";
import type { Between } from "../../core/refs/between.ts";
import type { Again } from "../../core/refs/one-formula.ts";
import { cellThrough } from "../../core/refs/plan.ts";
import type { HolderChange } from "../../core/refs/types.ts";
import type { Region, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { cellOf, grownNow } from "./grown.ts";
import { noTotalFact } from "./no-total.ts";
import type { BatchFacts } from "./phases.ts";

const AND = new Intl.ListFormat("en", { type: "conjunction" });
type Rewrite = StructureFact["rewrites"][number];

const regionOn = (s: SheetModel, model: WorkbookModel, row: number, col: number): Region | null =>
  regionsOf(s, model).find(
    (r) =>
      row >= r.range.top &&
      row <= r.range.bottom + 1 &&
      col >= r.range.left &&
      col <= r.range.right + 1,
  ) ?? null;

const areaText = (r: Region): string => formatA1(r.range, null);

function lineWord(c: HolderChange, n: number): string {
  return c.axis === "row" ? String(n) : columnLetters(n);
}

/** A line's label: a row's label, a column's header in its region. */
function labelOfLine(
  model: WorkbookModel,
  s: SheetModel,
  c: HolderChange,
  n: number,
): string | null {
  if (c.axis === "row") {
    const r = regionOn(s, model, n, 1) ?? undefined;
    return rowLabel(s, r, n);
  }
  for (const r of regionsOf(s, model)) {
    const p = r.columns.find((x) => x.col === n);
    if (p?.header !== null && p?.header !== undefined) return p.header;
  }
  return null;
}

function whatOf(before: WorkbookModel, after: WorkbookModel, c: HolderChange): string | null {
  const was = before.sheets.find((x) => x.key === c.sheet);
  const now = after.sheets.find((x) => x.key === c.sheet);
  if (was === undefined || now === undefined) return null;
  const n = Math.abs(c.delta);
  const lines = c.axis === "row" ? "rows" : "columns";
  const one = c.axis === "row" ? "row" : "column";
  const first = c.at;
  const last = c.at + n - 1;
  const span =
    n === 1
      ? `${one} ${lineWord(c, first)}`
      : `${lines} ${lineWord(c, first)} to ${lineWord(c, last)}`;
  const region = regionOn(now, after, first, c.axis === "row" ? 1 : first);
  const into = region === null ? "" : `, in region ${areaText(region)}`;
  if (c.delta > 0) {
    if (first === 1) return `${now.name} ${span} inserted at the start${into}`;
    // The line above as the base numbers it: a batch applies its changes from the bottom up, so none has moved it.
    const label = labelOfLine(before, was, c, first - 1);
    const named = label === null ? "" : ` ("${label}")`;
    return `${now.name} ${span} inserted after ${one} ${lineWord(c, first - 1)}${named}${into}`;
  }
  const labels: string[] = [];
  for (let k = first; k <= last; k++) {
    const label = labelOfLine(before, was, c, k);
    if (label !== null) labels.push(`"${label}"`);
  }
  const named = labels.length === 0 ? "" : ` (${AND.format(labels)})`;
  return `${now.name} ${span} deleted${named}${into}`;
}

function totalOf(after: WorkbookModel, c: HolderChange): number | null {
  const s = after.sheets.find((x) => x.key === c.sheet);
  if (s === undefined || c.axis !== "row") return null;
  return regionOn(s, after, c.at, 1)?.totalRow ?? null;
}

/** "the total row" for a cell of a region's total row; null for any other place. */
export function whereOf(after: WorkbookModel, at: CellAt): string | null {
  const s = after.sheets.find((x) => x.key === at.sheet);
  if (s === undefined) return null;
  const r = regionsOf(s, after).find(
    (x) => x.totalRow === at.row && at.col >= x.range.left && at.col <= x.range.right,
  );
  return r === undefined ? null : "the total row";
}

/** A rewritten cell that is a moved row of its column's fill: a data row of a formula column. */
export function isFillRow(after: WorkbookModel, at: CellAt): boolean {
  const s = after.sheets.find((x) => x.key === at.sheet);
  if (s === undefined) return false;
  return regionsOf(s, after).some((r) => {
    if (at.row < r.data.first || at.row > r.data.last) return false;
    const p = r.columns.find((x) => x.col === at.col);
    return p !== undefined && p.role === "formula" && p.group !== null;
  });
}

/**
 * The fills whose column formula changed: a region column's printed formula, before and after, on every sheet, so a
 * column of another sheet that reads the moved lines is named as well, with its sheet unless it is `home`'s. The
 * card reads it over the turn, base to draft, with no home (followed.ts).
 */
export function fillsChanged(
  before: WorkbookModel,
  after: WorkbookModel,
  home: SheetKey | null,
): Rewrite[] {
  const formulas = (s: SheetModel, m: WorkbookModel): Map<string, string> => {
    const out = new Map<string, string>();
    for (const r of regionsOf(s, m))
      for (const p of r.columns)
        if (p.role === "formula" && p.group !== null)
          out.set(p.header ?? columnLetters(p.col), p.group.firstFormula);
    return out;
  };
  const out: Rewrite[] = [];
  for (const now of after.sheets) {
    const was = before.sheets.find((x) => x.key === now.key);
    if (was === undefined) continue;
    const a = formulas(was, before);
    const on = now.key === home ? "" : `${quoteSheet(now.name)} `;
    for (const [col, f] of formulas(now, after))
      if (a.has(col) && a.get(col) !== f)
        out.push({ at: `${on}column ${col}`, holder: "cells", now: f, where: null });
  }
  return out;
}

/** Each rule and validation range whose text changed, by its place in the sheet's list. */
function rulesChanged(before: WorkbookModel, after: WorkbookModel, c: HolderChange): Rewrite[] {
  const was = before.sheets.find((x) => x.key === c.sheet);
  const now = after.sheets.find((x) => x.key === c.sheet);
  if (was === undefined || now === undefined) return [];
  const sq = (
    at: readonly {
      readonly top: number;
      readonly left: number;
      readonly bottom: number;
      readonly right: number;
    }[],
  ) => at.map((r) => formatA1(r, null)).join(" ");
  const out: Rewrite[] = [];
  now.conditional.forEach((cf, i) => {
    const old = was.conditional[i];
    if (old !== undefined && sq(old.at) !== sq(cf.at))
      out.push({
        at: `conditional format ${sq(cf.at)}`,
        holder: "conditional",
        now: "",
        where: null,
      });
  });
  now.validations.forEach((v, i) => {
    const old = was.validations[i];
    if (old !== undefined && sq(old.at) !== sq(v.at))
      out.push({ at: `validation ${sq(v.at)}`, holder: "validation", now: "", where: null });
  });
  return out;
}

/** The references a line change rewrote, as the receipt counts them. */
function rewritesOf(
  before: WorkbookModel,
  after: WorkbookModel,
  all: readonly Rewrite[],
  c: HolderChange,
): Rewrite[] {
  const home = after.sheets.find((x) => x.key === c.sheet);
  const cells: Rewrite[] = [];
  for (const r of all) {
    if (
      r.holder !== "cells" &&
      r.holder !== "names" &&
      r.holder !== "tables" &&
      r.holder !== "chart_series"
    )
      continue;
    if (r.holder !== "cells") {
      cells.push(r);
      continue;
    }
    const at = cellOf(after, r.at);
    if (at === null || isFillRow(after, at)) continue;
    const local = home !== undefined && at.sheet === home.key;
    const shown = local ? r.at.slice(r.at.lastIndexOf("!") + 1) : r.at;
    cells.push({ ...r, at: shown, where: whereOf(after, at) });
  }
  return [...cells, ...fillsChanged(before, after, c.sheet), ...rulesChanged(before, after, c)];
}

/** A note or thread a delete took, with its text, so the model can tell the user what went. */
function withNoteText(before: WorkbookModel, removed: readonly string[]): string[] {
  return removed.map((r) => {
    const m = /^(?:note|threaded comment) (.+)!([A-Z]+)(\d+)$/u.exec(r);
    if (m === null) return r;
    const name = (m[1] ?? "").replace(/^'(.*)'$/u, "$1").replaceAll("''", "'");
    const sheet = before.sheets.find((x) => x.name === name);
    let col = 0;
    for (const ch of m[2] ?? "") col = col * 26 + ch.charCodeAt(0) - 64;
    const note = sheet?.notes.find((n) => n.at.row === Number(m[3]) && n.at.col === col);
    const text = note?.text.replace(/\s+/gu, " ").trim() ?? "";
    if (text === "") return r;
    return `${r} "${text.length > 120 ? `${text.slice(0, 119)}…` : text}"`;
  });
}

/** Between facts an insert's structure line names; past this many the rest are counted. */
const BETWEEN = 8;

/**
 * Each column of an insert's new rows between two formulas: "Sheet1!E5 takes the formula of E4 and E6", "Sheet1!O12
 * takes the formula of O11, over its own row", "Sheet1!O12 takes the formula of O11, as O10 does", or "Sheet1!C5 left
 * empty, as C4 and C6 hold different formulas"; the cells that take one first.
 */
function betweenFacts(after: WorkbookModel, cols: readonly Between[]): string[] {
  const text = cols.toSorted((x, y) => Number(y.took) - Number(x.took)).map((b) => {
    const name = after.sheets.find((x) => x.key === b.at.sheet)?.name ?? null;
    const area = { top: b.at.row, left: b.at.col, bottom: b.last, right: b.at.col };
    const [up, down] = [b.at.row - 1, b.last + 1].map((row) => `${columnLetters(b.at.col)}${row}`);
    const one = b.last === b.at.row;
    const takes = `${formatA1(area, name)} ${one ? "takes" : "take"} the formula of ${up}`;
    if (b.took && b.above === "total") return `${takes}, as a row of the block ${down} totals`;
    if (b.took && b.above === "run") return `${takes}, as ${columnLetters(b.at.col)}${b.at.row - 2} does`;
    if (b.took) return b.above === "row" ? `${takes}, over its own row` : `${takes} and ${down}`;
    const [a, z] = b.value === "above" ? ["value", "formula"] : ["formula", "value"];
    const why =
      b.value === null
        ? `${up} and ${down} hold different formulas`
        : `${up} holds a ${a} and ${down} a ${z}`;
    return `${formatA1(area, name)} left empty, as ${why}`;
  });
  if (text.length <= BETWEEN) return text;
  return [...text.slice(0, BETWEEN), `and ${text.length - BETWEEN} more columns between formulas`];
}

type Past = NonNullable<StructureFact["past"]>;

/** Each cell under an insert's rows whose column carries a value from row to row, and which reads past them. */
const pastOf = (after: WorkbookModel, cells: readonly Again[]): Past =>
  cells.flatMap((a) => {
    const s = after.sheets.find((x) => x.key === a.at.sheet);
    const held = s?.cells.get(a.at.row, a.at.col)?.formula;
    if (s === undefined || held == null) return [];
    const at = formatA1({ top: a.at.row, left: a.at.col, bottom: a.at.row, right: a.at.col }, s.name);
    return [{ at, keeps: `=${shownFormula(held.stored)}`, on: `=${shownFormula(a.stored)}` }];
  });

/** "Sheet1!E6 keeps =E4+C6, which reads past what was put in above it; E6: =E5+C6 goes on from there". */
function pastFacts(past: Past): string[] {
  const text = past.map((p) => `${p.at} keeps ${p.keeps}, which reads past what was put in above it; ${p.at.slice(p.at.lastIndexOf("!") + 1)}: ${p.on} goes on from there`);
  return text.length <= BETWEEN
    ? text
    : [...text.slice(0, BETWEEN), `and ${text.length - BETWEEN} more cells read past what was put in above them`];
}

/** Line `n` of a change's axis as the changes leave it; null when one deletes it. */
function through(c: HolderChange, n: number, changes: readonly HolderChange[]): number | null {
  const row = c.axis === "row";
  const at = cellThrough({ sheet: c.sheet, row: row ? n : 1, col: row ? 1 : n }, changes);
  return at === null ? null : row ? at.row : at.col;
}

/** Runs of moved lines a change names. */
const RUNS = 3;

/**
 * The lines below a change of a batch of several, base to saved: "rows 5 to 7 are now 4 to 6", each run that moved
 * alike, as the batch's changes leave them; each change alone counts its own lines in its own step's numbers, which
 * read as the rows moving one way and then another. A batch goes bottom up, so each change names base lines, and the
 * lines between two changes' edges move alike: each such run is looked at once.
 */
function netMoved(was: SheetModel, c: HolderChange, changes: readonly HolderChange[]): string {
  const name = (n: number): string => lineWord(c, n);
  const last =
    c.axis === "row"
      ? (was.cells.rowNumbers().at(-1) ?? 0)
      : most(was.cells.rowNumbers().map((r) => was.cells.row(r).at(-1)?.at.col ?? 0), 0);
  const start = c.delta > 0 ? c.at : c.at - c.delta;
  const edges = changes
    .filter((x) => x.sheet === c.sheet && x.axis === c.axis)
    .flatMap((x) => (x.delta > 0 ? [x.at] : [x.at, x.at - x.delta]));
  const marks = [...new Set([start, last + 1, ...edges])]
    .filter((m) => m >= start && m <= last + 1)
    .sort((a, b) => a - b);
  const runs: { first: number; last: number; to: number }[] = [];
  for (const [k, first] of marks.entries()) {
    const end = (marks[k + 1] ?? first) - 1;
    const to = through(c, first, changes);
    if (end < first || to === null || to === first) continue;
    const run = runs.at(-1);
    if (run?.last === first - 1 && run.to + first - run.first === to) run.last = end;
    else runs.push({ first, last: end, to });
  }
  if (runs.length === 0) return "nothing below moved";
  const [one, lines] = c.axis === "row" ? ["row", "rows"] : ["column", "columns"];
  // Of many rows put in one by one, each line would name every run below it: the nearest are enough to read it by.
  const more = runs.length > RUNS + 1 ? runs.splice(RUNS).length : 0;
  const said = runs
    .map((r) =>
      r.first === r.last
        ? `${one} ${name(r.first)} is now ${name(r.to)}`
        : `${lines} ${name(r.first)} to ${name(r.last)} are now ${name(r.to)} to ${name(r.to + r.last - r.first)}`,
    )
    .join(", ");
  return more === 0 ? said : `${said}, and ${more} more runs of ${lines} below those moved too`;
}

/**
 * An insert under lines its batch deletes, which goes in their place: "Sheet1 1 row inserted in the place of rows 3 to
 * 4, which this save deletes; it is now row 3". Null for one under a line the batch keeps, which whatOf names.
 */
function inPlaceOf(
  after: WorkbookModel,
  c: HolderChange,
  changes: readonly HolderChange[],
): string | null {
  const now = after.sheets.find((x) => x.key === c.sheet);
  let top = c.at;
  while (top > 1 && through(c, top - 1, changes) === null) top--;
  const first = through(c, c.at, changes.slice(changes.indexOf(c) + 1));
  if (now === undefined || top === c.at || first === null) return null;
  const [one, lines] = c.axis === "row" ? ["row", "rows"] : ["column", "columns"];
  const n = c.delta;
  const gone =
    top === c.at - 1
      ? `${one} ${lineWord(c, top)}`
      : `${lines} ${lineWord(c, top)} to ${lineWord(c, c.at - 1)}`;
  const it =
    n === 1
      ? `it is now ${one} ${lineWord(c, first)}`
      : `they are now ${lines} ${lineWord(c, first)} to ${lineWord(c, first + n - 1)}`;
  const region = regionOn(now, after, first, c.axis === "row" ? 1 : first);
  const into = region === null ? "" : `, in region ${areaText(region)}`;
  const put = `${n} ${n === 1 ? one : lines} inserted in the place of ${gone}`;
  return `${now.name} ${put}, which this save deletes; ${it}${into}`;
}

/** "the line under row 7, the last until now, is under row 9": the closing line of a list that rows were added to. */
const edgeText = ({ side, from, to }: BatchFacts["edges"][number]): string =>
  `the line ${side === "bottom" ? `under row ${from}, the last` : `over row ${from}, the first`} until now, is ${side === "bottom" ? "under" : "over"} row ${to}`;

export function structureOf(
  before: WorkbookModel,
  after: WorkbookModel,
  facts: BatchFacts,
  s: StructureFact,
): StructureFact {
  const c = facts.changes.find((x) => x.op === s.op);
  if (c === undefined) return s;
  // A batch of several changes on one axis says where the lines below each land in the saved file, which the folder
  // is laid out from again, and names an insert in the place of lines it deletes by them.
  const was = before.sheets.find((x) => x.key === c.sheet);
  const several =
    facts.changes.filter((x) => x.sheet === c.sheet && x.axis === c.axis).length > 1 &&
    was !== undefined;
  const went = several ? netMoved(was, c, facts.changes) : s.moved;
  const ins = c.delta > 0;
  const above = ins && c.at > 1 ? c.at - 1 : null;
  const below = facts.looksBelow.get(s.op);
  const from = below === undefined ? above : `${below}, the data right below`;
  const classes = from === null || c.axis !== "row" ? [] : [`classes from row ${from}`];
  const edge = facts.edges.filter((e) => e.op === s.op).map(edgeText);
  const between = betweenFacts(after, facts.between.filter((b) => b.op === s.op));
  const past = pastOf(after, facts.past.filter((a) => a.op === s.op));
  const what = later(() => (several && c.delta > 0 ? inPlaceOf(after, c, facts.changes) : null) ?? whatOf(before, after, c) ?? s.what);
  const moved = later(() => {
    const total = totalOf(after, c);
    return total === null ? went : `${went}. The total row is ${total}`;
  });
  const rewrites = later(() => rewritesOf(before, after, facts.rewrites.get(s.op)?.all() ?? s.rewrites, c));
  const more = later(() => {
    const lone = noTotalFact(after, c, facts.changes.length === 1);
    return [...classes, ...edge, ...between, ...pastFacts(past), ...(lone === null ? [] : [lone])];
  });
  return {
    ...s,
    // What goes through all of a long list is made as somebody reads it.
    get what() {
      return what();
    },
    get moved() {
      return moved();
    },
    get rewrites() {
      return rewrites();
    },
    widened: grownNow(after, s.widened, facts.changes.slice(facts.changes.indexOf(c) + 1)),
    removed: withNoteText(before, s.removed),
    get facts() {
      return more();
    },
    ...(past.length === 0 ? {} : { past }),
  };
}
