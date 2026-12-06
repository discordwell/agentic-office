// What a workbook refusal opens in the ledger: the one corrected call retryFor gives, the cells it names (its own,
// its holders, its candidates, the call's targets and the corrected call's), and the asked text. The input is the
// call rewritten to the current draft by the base rule, so a corrected call names current addresses. A later
// applied call of the same tool on one of these names closes it.
import type { RefusalFacts, RefusalReason } from "@agentic-office/contracts";
import { retryFor } from "@agentic-office/contracts/results";
import { columnLetters, parseA1, quoteSheet } from "@agentic-office/types";

type Input = Readonly<Record<string, unknown>>;
const LISTS: Readonly<Record<string, readonly [string, string]>> = {
  "sheet.set": ["cells", "at"],
  "sheet.fill": ["fills", "range"],
  "sheet.format": ["targets", "range"],
};

const text = (v: unknown): string | null => (typeof v === "string" ? v : null);

const MAX = 500;

/** "D7" on the call's sheet as "Lines!D7", and a range as each of its cells, as targets() names them. */
function onSheet(at: string, sheet: string | null): string[] {
  const p = parseA1(at);
  const name = p.ok ? (p.sheet ?? sheet) : null;
  if (!p.ok || name === null) return [at];
  const out: string[] = [];
  const r = p.range;
  for (let row = r.top; row <= r.bottom && out.length < MAX; row++)
    for (let col = r.left; col <= r.right && out.length < MAX; col++)
      out.push(`${quoteSheet(name)}!${columnLetters(col)}${row}`);
  return out;
}

/** The addresses a wire input names, with its sheet. */
function inputCells(tool: string, input: Input): string[] {
  const list = LISTS[tool];
  const sheet = text(input["sheet"]);
  if (list !== undefined) {
    const items = Array.isArray(input[list[0]]) ? (input[list[0]] as Input[]) : [];
    return items.flatMap((i) => {
      const at = text(i[list[1]]);
      return at === null ? [] : onSheet(at, sheet);
    });
  }
  const lines = (key: "rows" | "columns", word: string): string[] => {
    const v = input[key];
    const items = Array.isArray(v) ? (v as Input[]) : [];
    return items.map((i) => `${quoteSheet(sheet ?? "")}!${word} ${String(i["at"])}`);
  };
  if (tool === "sheet.delete") return [...lines("rows", "row"), ...lines("columns", "column")];
  const ops = Array.isArray(input["ops"]) ? (input["ops"] as unknown[]) : [];
  if (tool === "doc.revert") return ops.flatMap((o) => (typeof o === "number" ? [`op:${o}`] : []));
  return ops.flatMap((o) => {
    const name =
      typeof o === "object" && o !== null
        ? Object.values(o as Input).find((v) => typeof v === "string" && v !== "")
        : undefined;
    return typeof name === "string" ? [`sheet ${name}`] : [];
  });
}

/** Every cell a refusal names: its own address, its holders, matches and candidates. */
function reasonCells(reason: RefusalReason, sheet: string | null): string[] {
  const r = reason as Readonly<Record<string, unknown>>;
  const out: string[] = [];
  const add = (v: unknown): void => {
    if (typeof v === "string") out.push(...onSheet(v, sheet));
  };
  add(r["at"]);
  add(r["topLeft"]);
  for (const key of ["holders", "matches", "closest", "readings", "readers", "cells"]) {
    const list = r[key];
    if (Array.isArray(list)) for (const x of list as Input[]) add(x["at"]);
  }
  return out;
}

export function sheetRefusalFacts(
  reason: RefusalReason,
  tool: `${string}.${string}`,
  input: Input,
): RefusalFacts {
  const corrected = retryFor(reason, tool, input);
  const sheet = text(input["sheet"]);
  const targets = inputCells(tool, input);
  const fixed = corrected === null ? [] : inputCells(corrected.tool, corrected.input);
  const ops = reason.code === "revert_blocked" ? reason.dependents.map((d) => `op:${d}`) : [];
  return {
    corrected,
    anchor: null,
    closers: [...new Set([...reasonCells(reason, sheet), ...targets, ...fixed, ...ops])],
    asked: targets.slice(0, 3).join(", ") || tool,
  };
}
