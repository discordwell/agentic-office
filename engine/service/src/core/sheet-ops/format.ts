// format: like copies the named cell's exact xf (with keepNumber, each cell's own number format kept); style takes the class's xf whose protection equals each target
// cell's, else the class's most used; props takes an existing xf equal to the cell's with those properties
// changed, and appends one only when none exists. A cell never silently gains or loses a protection flag.
import type { RefusalReason } from "@agentic-office/contracts";
import {
  formatA1,
  type Area,
  type CellAt,
  type FormatCells,
  type FormatProps,
  type OpId,
  type RangeAt,
  type RuleMove,
  type XfIndex,
} from "@agentic-office/types";
import { contrast, inkHex } from "../checks/sheet-look.ts";
import { argbOf } from "../sheet-write/index.ts";
import type { SheetModel, StyleClass, WorkbookModel } from "../sml/index.ts";
import { startXf } from "./classes.ts";
import { filteredOut, filterRefusal } from "./filter-check.ts";
import type { RuleGrowth } from "./fill-rules.ts";
import { plannedMerge } from "./merges.ts";
import { LineLooks, lineCells, linesOf, wholeAxis } from "./format-lines.ts";
import { listProblem, listSheetGone } from "./rule-list.ts";
import { nthOn } from "./rule-nth.ts";
import { plannedRule } from "./rule-plan.ts";
import {
  addressAt,
  cellsOf,
  refuse,
  sheetOf,
  sizeOf,
  writableSheet,
  type CellWrite,
  type PlanContext,
  type Planned,
} from "./context.ts";

type Target = FormatCells["targets"][number];

const invalid = (path: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path, problem, expected, didYouMean: null }],
});

/** Where a number format code stops parsing: an unclosed quote or bracket, or more than four sections. */
export function formatProblem(
  code: string,
): { readonly position: number; readonly problem: string } | null {
  let sections = 1;
  for (let i = 0; i < code.length; i++) {
    const ch = code[i];
    if (ch === "\\") i++;
    else if (ch === '"') {
      const end = code.indexOf('"', i + 1);
      if (end < 0) return { position: i + 1, problem: "a quote is not closed" };
      i = end;
    } else if (ch === "[") {
      const end = code.indexOf("]", i + 1);
      if (end < 0) return { position: i + 1, problem: "a bracket is not closed" };
      i = end;
    } else if (ch === ";") sections++;
  }
  if (sections > 4) return { position: code.length, problem: "more than four sections" };
  return code.trim() === "" ? { position: 0, problem: "an empty code" } : null;
}

function propsProblem(p: FormatProps, k: number): RefusalReason | null {
  if (Object.keys(p).length === 0)
    return invalid(`targets[${k}]`, "no property to set", "like, style, or at least one property");
  if (p.numberFormat !== undefined) {
    const bad = formatProblem(p.numberFormat);
    if (bad !== null)
      return invalid(
        `targets[${k}].numberFormat`,
        `${bad.problem} at position ${bad.position}`,
        "a number format code such as $#,##0",
      );
  }
  for (const key of ["fill", "color"] as const) {
    const v = p[key];
    if (typeof v === "string" && argbOf(v) === null)
      return invalid(
        `targets[${k}].${key}`,
        `"${v}" is not a colour`,
        "six hex digits such as 1F4E79, or null",
      );
  }
  return null;
}

const counts = new WeakMap<WorkbookModel, Map<number, number>>();
/** How many cells of the workbook carry each xf. */
function xfCounts(model: WorkbookModel): Map<number, number> {
  let m = counts.get(model);
  if (m !== undefined) return m;
  m = new Map();
  for (const s of model.sheets)
    for (const r of s.cells.rowNumbers())
      for (const c of s.cells.row(r)) m.set(c.xf, (m.get(c.xf) ?? 0) + 1);
  counts.set(model, m);
  return m;
}

/** The class's xf whose protection equals the cell's, else the class's most used. */
function classXf(model: WorkbookModel, cls: StyleClass, from: XfIndex): XfIndex {
  const want = model.styles.xf(from)?.protection;
  const same = cls.xfs.find((x) => {
    const p = model.styles.xf(x)?.protection;
    return (
      p !== undefined && want !== undefined && p.locked === want.locked && p.hidden === want.hidden
    );
  });
  if (same !== undefined) return same;
  const n = xfCounts(model);
  return [...cls.xfs].sort((a, b) => (n.get(b) ?? 0) - (n.get(a) ?? 0))[0] ?? from;
}

function xfOf(
  ctx: PlanContext,
  t: Target,
  k: number,
): ((at: CellAt, from: XfIndex) => XfIndex) | RefusalReason {
  if ("like" in t) {
    const like = sheetOf(ctx.model, t.like.sheet);
    if (like === undefined)
      return invalid(`targets[${k}].like`, "the cell's sheet is not in the workbook", "a cell");
    const xf = startXf(like, t.like);
    // only: each cell's own look with those parts of the named cell's. keepNumber: the named cell's look over each
    // cell, the cell's own number format kept.
    const { only } = t;
    if (only !== undefined) return (_at, from) => ctx.styles.withPartsOf(from, xf, only);
    return t.keepNumber === true ? (_at, from) => ctx.styles.withNumberOf(xf, from) : () => xf;
  }
  if ("style" in t) {
    const cls = ctx.model.styles.classes.find((c) => c.id === t.style);
    if (cls === undefined)
      return {
        code: "style_not_found",
        style: t.style,
        type: "character",
        latent: false,
        candidates: ctx.model.styles.classes.map((c) => ({
          id: c.id,
          name: `${c.label} (${c.cells} cells)`,
        })),
      };
    return (_at, from) => classXf(ctx.model, cls, from);
  }
  if (!("props" in t)) return (_at, from) => from;
  const { props } = t;
  const bad = propsProblem(props, k);
  if (bad !== null) return bad;
  return (_at, from) => ctx.styles.withProps(from, props);
}

/** A target that formats cells; one with a width alone changes only its columns, which the layout phase writes. */
export const formatsCells = (t: Target): boolean => "like" in t || "style" in t || "props" in t;

/** The cells a target writes: its range when it formats cells, a table's header row else. */
export const cellsFormatted = (t: Target): number =>
  formatsCells(t) ? sizeOf(t.range) : t.table === undefined ? 0 : t.range.right - t.range.left + 1;

const cellKey = (at: CellAt): string => `${String(at.sheet)}!${at.row},${at.col}`;

/** Each cell of a table's header row: the workbook's tables' and those the op makes. */
function headerCells(ctx: PlanContext, op: FormatCells): Set<string> {
  const out = new Set<string>();
  const add = (r: RangeAt): void => {
    for (const at of cellsOf({ ...r, bottom: r.top })) out.add(cellKey(at));
  };
  for (const s of ctx.model.sheets) for (const t of s.tables) if (t.header) add(t.range);
  for (const t of op.targets) if (t.table !== undefined) add(t.range);
  return out;
}

/** The theme's text or background colour (dk1, lt1), whichever has the higher contrast on `fill`. */
function inkOn(ctx: PlanContext, fill: string): string {
  const [text, back] = [inkHex(ctx.model, "dk1"), inkHex(ctx.model, "lt1")];
  return contrast(back, fill) > contrast(text, fill) ? back : text;
}

/**
 * A fill a target sets on a table's header cell, with no font colour, gives the cell a font colour of its own where
 * its font's is its style's (inkOn): else Excel draws the table style's font on that fill, as a table style's white
 * header font drawn over a pale fill set after the table was made.
 */
function inked(
  ctx: PlanContext,
  t: Target,
  heads: ReadonlySet<string>,
): (at: CellAt, x: XfIndex) => XfIndex {
  const fill =
    "props" in t && typeof t.props.fill === "string" && t.props.color === undefined
      ? argbOf(t.props.fill)?.slice(2)
      : undefined;
  if (fill === undefined) return (_at, x) => x;
  const ink = inkOn(ctx, fill);
  return (at, x) => (heads.has(cellKey(at)) ? ctx.styles.withOwnInk(x, ink) : x);
}

/** A cell a new table heads, in its own look: a fill of its own gives it a font colour that reads there, as inked. */
function headed(ctx: PlanContext, x: XfIndex): XfIndex {
  const s = ctx.model.styles;
  // The model reads the file's entries, theme colours worked out; the writer the ones this save appended.
  const fill =
    x < s.xfs.length ? s.xf(x)?.own.fill === true && s.classOf(x)?.fill : ctx.styles.ownFill(x);
  return typeof fill === "string" ? ctx.styles.withOwnInk(x, inkOn(ctx, fill)) : x;
}

/**
 * Targets apply in the order sent, and a later one that reaches a cell an earlier one formatted builds on it, as
 * formatting a range in Excel and then part of it does: a style, then bold on its last row. A table's header row
 * keeps the look its cells had or an earlier target gave them; Excel draws a table style's font colour over a cell's
 * that is its style's, so a header with a fill of its own takes a font colour that reads on it (headed), as a fill set
 * on a header after the table takes one (inked).
 */
export function planFormat(ctx: PlanContext, op: FormatCells, id: OpId): Planned {
  const writes: CellWrite[] = [];
  const planned = new Map<string, number>();
  const heads = headerCells(ctx, op);
  const lines = new LineLooks(ctx.linesBefore?.() ?? []);
  for (const [k, t] of op.targets.entries()) {
    const sheet = writableSheet(ctx.model, t.range.sheet);
    if ("code" in sheet) return refuse(sheet);
    if (cellsFormatted(t) === 0) continue;
    if (!ctx.styles.writable && "props" in t)
      return refuse(
        invalid(
          `targets[${k}]`,
          `${addressAt(ctx.model, cellsOf(t.range)[0] as CellAt)}: the workbook has no styles part`,
          "like or style",
        ),
      );
    const xf = xfOf(ctx, t, k);
    if (typeof xf !== "function") return refuse(xf);
    const own = inked(ctx, t, heads);
    const put = (at: CellAt, next: (from: XfIndex) => XfIndex): void => {
      const key = cellKey(at);
      const was = planned.get(key);
      const first = (): XfIndex => ctx.xfBefore?.(at) ?? lines.start(sheet, at);
      const from = was === undefined ? first() : (writes[was]?.xf ?? first());
      const w: CellWrite = { op: id, at, xf: next(from), how: "written" };
      if (was === undefined) planned.set(key, writes.push(w) - 1);
      else writes[was] = w;
    };
    const axis = wholeAxis(t.range);
    if (formatsCells(t) && axis === null)
      for (const at of cellsOf(t.range)) put(at, (from) => own(at, xf(at, from)));
    if (formatsCells(t) && axis !== null) {
      const written = [...(ctx.writtenBefore?.(sheet.key) ?? []), ...writes.map((w) => w.at)];
      for (const at of lineCells(sheet, t.range, axis, written, lines))
        put(at, (from) => own(at, xf(at, from)));
      for (const { line, at } of linesOf(t.range, axis))
        lines.set({ op: id, line, xf: xf(at, lines.xf(sheet, line) ?? (0 as XfIndex)) });
    }
    if (t.table !== undefined)
      for (const at of cellsOf({ ...t.range, bottom: t.range.top }))
        put(at, (from) => headed(ctx, from));
  }
  const rules = rulesMoved(ctx, op);
  if (!Array.isArray(rules)) return refuse(rules);
  const looks = lines.writes;
  return {
    ok: true,
    writes,
    ...(rules.length === 0 ? {} : { rules }),
    ...(looks.length === 0 ? {} : { lines: looks }),
  };
}

// Its fields are the call's, which a save's folder does not show: ao/xlsx/refusals.ts leaves out an expected that
// says it names fields.
const NEW_LIST =
  'a new rule as a drop-down list on cells no validation covers, its fields no `from`, `to` its cells, `list` its choices, \'"Yes,No"\' or a range';

const meets = (a: readonly Area[], b: readonly Area[]): boolean =>
  a.some((x) =>
    b.some((y) => x.left <= y.right && y.left <= x.right && x.top <= y.bottom && y.top <= x.bottom),
  );

/** Why a rule with no `from` cannot be a new drop-down list on its cells, or null when it can. */
function newListProblem(model: WorkbookModel, sheet: SheetModel, r: RuleMove): string | null {
  if (r.kind !== "validation" || r.list === undefined)
    return "a new rule is a drop-down list or a colour rule";
  if (r.to.length === 0) return "a new list names the cells it goes on";
  const held = sheet.validations.find((v) => meets(v.at, r.to));
  if (held !== undefined)
    return `${held.at.map((a) => formatA1(a, null)).join(" ")} has a validation already, and a cell takes one`;
  return listProblem(model, r.list);
}

/**
 * The op's conditional formats and drop-down lists moved or removed, each named by its areas as the file holds them, its
 * filter buttons and its merges.
 */
function rulesMoved(ctx: PlanContext, op: FormatCells): RuleGrowth[] | RefusalReason {
  const out: RuleGrowth[] = [];
  for (const [k, r] of (op.rules ?? []).entries()) {
    const sheet = writableSheet(ctx.model, r.sheet);
    if ("code" in sheet) return sheet;
    if (r.kind === "merge") {
      const merge = plannedMerge(ctx, sheet, r, k, [...(ctx.rulesBefore?.() ?? []), ...out]);
      if ("code" in merge) return merge;
      out.push(merge);
      continue;
    }
    if (r.kind === "filter") {
      const why = filterRefusal(ctx.doc, sheet, r, k);
      if (why !== null) return why;
      const from = sheet.autoFilter === null ? [] : [{ ...sheet.autoFilter, sheet: sheet.key }];
      out.push({ sheet: r.sheet, kind: "filter", from, to: r.to, ...(r.to.length === 0 ? { shows: filteredOut(ctx.doc, sheet) } : {}) });
      continue;
    }
    const gone = r.list === undefined ? null : listSheetGone(ctx.model, r.list);
    if (gone !== null) return gone;
    const planned = plannedRule(ctx, sheet, r);
    if ("code" in planned) return planned;
    if (r.from.length === 0 && planned.make !== undefined) {
      out.push(planned);
      continue;
    }
    if (r.from.length === 0) {
      const made = out.filter(
        (m) => m.sheet === r.sheet && m.from.length === 0 && m.make === undefined,
      );
      const why = made.some((m) => meets(m.to, r.to))
        ? "two new lists of the op take the same cells, and a cell takes one"
        : newListProblem(ctx.model, sheet, r);
      if (why !== null) return invalid(`rules[${k}]`, why, NEW_LIST);
      out.push(planned);
      continue;
    }
    const held = r.kind === "conditional" ? sheet.conditional : sheet.validations;
    const rule = nthOn<(typeof held)[number]>(
      held.filter((h) => h.from === "main"),
      (h) => h.at,
      r,
    );
    const what = r.kind === "conditional" ? "conditional format" : "drop-down list";
    const at = r.from.map((a) => formatA1(a, null)).join(" ");
    if (rule === undefined)
      return invalid(
        `rules[${k}]`,
        `${sheet.name} has no ${what} on ${at}`,
        `a ${what}'s areas as the file holds them`,
      );
    if (r.list !== undefined) {
      const why =
        "type" in rule && rule.type === "list"
          ? listProblem(ctx.model, r.list)
          : `the ${what} on ${at} offers no list of choices`;
      if (why !== null)
        return invalid(`rules[${k}].list`, why, "a list's choices, or the cells it reads");
    }
    out.push(planned);
  }
  return out;
}
