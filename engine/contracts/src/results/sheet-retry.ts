// retryFor's workbook cases: the one corrected call a refusal has, made from the call as sent with only the named
// repair. A sheet, function, name, column header or label with exactly one candidate at edit distance 1 after
// folding; a malformed address with one reading; a miscounted row whose expect is in exactly one other cell of the
// column; a stale cell whose expect still holds; a fill with the cells it would overwrite listed; a write into a
// merge at its top-left; and the two XLOOKUP and XMATCH shapes as their legacy formulas.
import { parseA1 } from "@agentic-office/types";
import type { CorrectedCall, ToolName } from "@agentic-office/tools";
import type { RefusalReason } from "../refusal.ts";

type Input = Readonly<Record<string, unknown>>;
type Items = { readonly list: string; readonly at: string };
const LISTS: Readonly<Record<string, Items>> = {
  "sheet.set": { list: "cells", at: "at" },
  "sheet.fill": { list: "fills", at: "range" },
  "sheet.format": { list: "targets", at: "range" },
};

/** The cell "C14" lies in the wire range "Summary!C14:O14". */
function inside(range: unknown, cell: string): boolean {
  const r = typeof range === "string" ? parseA1(range) : null;
  const c = parseA1(cell);
  if (r === null || !r.ok || !c.ok) return false;
  const [a, b] = [r.range, c.range];
  return b.top >= a.top && b.bottom <= a.bottom && b.left >= a.left && b.right <= a.right;
}

const bare = (at: string): string =>
  at
    .slice(at.lastIndexOf("!") + 1)
    .replaceAll("$", "")
    .toUpperCase();
const isRecord = (v: unknown): v is Input =>
  typeof v === "object" && v !== null && !Array.isArray(v);

function distance(a: string, b: string): number {
  const row = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    let prev = row[0] ?? 0;
    row[0] = i;
    for (let j = 1; j <= b.length; j++) {
      const was = row[j] ?? 0;
      row[j] = Math.min(was + 1, (row[j - 1] ?? 0) + 1, prev + (a[i - 1] === b[j - 1] ? 0 : 1));
      prev = was;
    }
  }
  return row[b.length] ?? 0;
}

/** The one candidate at distance 1 after case folding, or null. */
function onlyNear(sent: string, candidates: readonly string[]): string | null {
  const near = candidates.filter((c) => distance(sent.toLowerCase(), c.toLowerCase()) <= 1);
  return near.length === 1 ? (near[0] ?? null) : null;
}

/** The call with each item `pick` chooses changed by `edit`; null when no item was picked. */
function editItems(
  tool: ToolName,
  input: Input,
  pick: (item: Input) => boolean,
  edit: (item: Input) => Input,
): Input | null {
  const l = LISTS[tool];
  if (l === undefined) return null;
  const items = Array.isArray(input[l.list]) ? (input[l.list] as unknown[]) : [];
  let hits = 0;
  const out = items.map((x) => {
    if (!isRecord(x) || !pick(x)) return x;
    hits++;
    return edit(x);
  });
  return hits === 0 ? null : { ...input, [l.list]: out };
}

const atIs =
  (tool: ToolName, at: string) =>
  (item: Input): boolean => {
    const l = LISTS[tool];
    const v = l === undefined ? undefined : item[l.at];
    return typeof v === "string" && bare(v) === bare(at);
  };

/** A function or name replaced in each formula text of the input that holds it. */
function inFormulas(input: Input, from: string, to: string): Input {
  const swap = (v: unknown): unknown =>
    typeof v === "string" && v.startsWith("=")
      ? v.replace(new RegExp(`\\b${from}\\b`, "giu"), to)
      : v;
  const walk = (v: unknown): unknown =>
    Array.isArray(v)
      ? v.map(walk)
      : isRecord(v)
        ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, k === "expect" ? x : walk(x)]))
        : swap(v);
  return walk(input) as Input;
}

/** The arguments of the first call of `name` in a formula, split at depth 0. */
function argsOf(
  formula: string,
  name: string,
): { start: number; end: number; args: string[] } | null {
  const at = formula.toUpperCase().indexOf(`${name}(`);
  if (at < 0) return null;
  const args: string[] = [];
  let depth = 0;
  let from = at + name.length + 1;
  for (let i = from; i < formula.length; i++) {
    const ch = formula[i];
    if (ch === "(") depth++;
    else if (ch === ")" && depth > 0) depth--;
    else if (ch === ")" || (ch === "," && depth === 0)) {
      args.push(formula.slice(from, i).trim());
      from = i + 1;
      if (ch === ")") return { start: at, end: i + 1, args };
    }
  }
  return null;
}

/** XLOOKUP of three arguments as INDEX and MATCH; XMATCH of two as MATCH. */
function legacy(formula: string): string | null {
  const x = argsOf(formula, "XLOOKUP");
  if (x !== null && x.args.length === 3) {
    const [v, lookup, ret] = x.args;
    return `${formula.slice(0, x.start)}INDEX(${ret},MATCH(${v},${lookup},0))${formula.slice(x.end)}`;
  }
  const m = argsOf(formula, "XMATCH");
  if (m !== null && m.args.length === 2)
    return `${formula.slice(0, m.start)}MATCH(${m.args[0]},${m.args[1]},0)${formula.slice(m.end)}`;
  return null;
}

function legacyCall(input: Input): Input | null {
  let changed = false;
  const walk = (v: unknown): unknown => {
    if (typeof v === "string" && v.startsWith("=")) {
      const l = legacy(v);
      if (l !== null) changed = true;
      return l ?? v;
    }
    return Array.isArray(v)
      ? v.map(walk)
      : isRecord(v)
        ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k, k === "expect" ? x : walk(x)]))
        : v;
  };
  const out = walk(input) as Input;
  return changed ? out : null;
}

function holdsNow(
  expect: unknown,
  now: { readonly shown: string; readonly raw: string; readonly formula: string | null },
): boolean {
  if (expect === undefined || expect === null || expect === "")
    return now.shown === "" && now.raw === "";
  if (typeof expect === "number") return Number(now.raw) === expect;
  return (
    typeof expect === "string" &&
    (expect === now.shown || expect === now.raw || expect === now.formula)
  );
}

type Code = RefusalReason["code"];
// An intersection, not Extract: tsc compared Fixer<"function_unknown" | "name_unknown"> with one code's and refused.
type Fixer<K extends Code> = (
  reason: RefusalReason & { readonly code: K },
  tool: ToolName,
  input: Input,
) => Input | null;
type AnyFixer = (reason: RefusalReason, tool: ToolName, input: Input) => Input | null;

/** sheet.insert's new rows with the key `from` of each renamed `to`; sheet.find's column. */
function renamedColumn(tool: ToolName, input: Input, from: string, to: string): Input | null {
  if (tool === "sheet.find") return input["column"] === from ? { ...input, column: to } : null;
  const rows = input["rows"];
  if (!isRecord(rows) || !Array.isArray(rows["values"])) return null;
  const values = (rows["values"] as unknown[]).map((v) =>
    isRecord(v)
      ? Object.fromEntries(Object.entries(v).map(([k, x]) => [k === from ? to : k, x]))
      : v,
  );
  return { ...input, rows: { ...rows, values } };
}

const nearName = (
  reason: RefusalReason & { readonly code: "function_unknown" | "name_unknown" },
  _tool: ToolName,
  input: Input,
): Input | null => {
  const to = onlyNear(reason.name, reason.nearest);
  return to === null ? null : inFormulas(input, reason.name, to);
};

/** Each refusal a workbook call can be corrected from, with its one corrected input; any other code has none. */
const FIXERS: { readonly [K in Code]?: Fixer<K> } = {
  sheet_not_found: (reason, _tool, input) => {
    const to = reason.sheet === "" ? null : onlyNear(reason.sheet, reason.candidates);
    return to === null || input["sheet"] !== reason.sheet ? null : { ...input, sheet: to };
  },
  address_malformed: (reason, tool, input) =>
    reason.didYouMean === null
      ? null
      : editItems(tool, input, atIs(tool, reason.given), (x) => ({
          ...x,
          [LISTS[tool]?.at ?? "at"]: reason.didYouMean,
        })),
  function_unknown: nearName,
  name_unknown: nearName,
  column_not_found: (reason, tool, input) => {
    const to = onlyNear(reason.key, reason.headers);
    return to === null ? null : renamedColumn(tool, input, reason.key, to);
  },
  label_not_found: (reason, tool, input) => {
    const near = onlyNear(
      reason.label,
      reason.closest.map((c) => c.text),
    );
    const field = reason.axis === "row" ? "row" : "column";
    return near === null
      ? null
      : editItems(
          tool,
          input,
          (x) => x[field] === reason.label,
          (x) => ({ ...x, [field]: near }),
        );
  },
  expected_value_mismatch: (reason, tool, input) => {
    const [only, ...more] = reason.holders;
    return only === undefined || more.length > 0 || tool !== "sheet.set"
      ? null
      : editItems(tool, input, atIs(tool, reason.at), (x) => ({ ...x, at: bare(only.at) }));
  },
  stale_cell: (reason, tool, input) =>
    holdsNow(firstExpect(tool, input, reason.at), reason.now)
      ? { ...input, base: reason.current }
      : null,
  fill_would_overwrite: (reason, tool, input) => {
    const cells = reason.cells.map((c) => bare(c.at));
    // Each fill takes the cells of its own range: one list on every fill named cells outside most.
    const own = (x: Input): string[] => cells.filter((c) => inside(x["range"], c));
    return tool !== "sheet.fill"
      ? null
      : editItems(
          tool,
          input,
          (x) => own(x).length > 0,
          (x) => ({
            ...x,
            overwrites: [
              ...(Array.isArray(x["overwrites"]) ? (x["overwrites"] as string[]) : []),
              ...own(x),
            ],
          }),
        );
  },
  in_merged_cell: (reason, tool, input) =>
    editItems(tool, input, atIs(tool, reason.range), (x) => ({
      ...x,
      [LISTS[tool]?.at ?? "at"]: bare(reason.topLeft),
    })),
  unsupported_in_v1: (reason, _tool, input) =>
    reason.capability === "dynamic_array_write" ? legacyCall(input) : null,
};

export function sheetCorrected(reason: RefusalReason, tool: ToolName, input: Input): Input | null {
  const fix = FIXERS[reason.code] as AnyFixer | undefined;
  return fix === undefined ? null : fix(reason, tool, input);
}

function firstExpect(tool: ToolName, input: Input, at: string): unknown {
  const l = LISTS[tool];
  const items =
    l === undefined || !Array.isArray(input[l.list]) ? [] : (input[l.list] as unknown[]);
  const hit = items.find((x) => isRecord(x) && atIs(tool, at)(x));
  return isRecord(hit) ? hit["expect"] : undefined;
}

/** The corrected call of a workbook tool's refusal, or null. */
export function sheetRetry(
  reason: RefusalReason,
  tool: ToolName,
  input: Input,
): CorrectedCall | null {
  if (!tool.startsWith("sheet.")) return null;
  const fixed = sheetCorrected(reason, tool, input);
  return fixed === null ? null : { tool, input: fixed };
}
