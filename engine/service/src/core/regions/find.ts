// sheet.find: the eight query kinds over every sheet, hidden ones included, or one sheet, narrowed to a column by
// letter or header. Each hit carries its whole row; formula, dependents and precedents hits are grouped by pattern;
// the total is exact, and up to `limit` hits are listed.
import type { FindHit, FindOutput, FindQuery, SheetFindInput } from "@agentic-office/contracts";
import { formatA1, type DraftRev } from "@agentic-office/types";
import type { WorkbookModel } from "../sml/model.ts";
import { cellHit, columnFormulaLine, columnHit, lineHit } from "./find-hits.ts";
import { byPattern, dependentsOf, precedentsOf } from "./find-refs.ts";
import {
  addressOf,
  kindOf,
  matchCells,
  notSearched,
  scopeOf,
  type FindRefusal,
} from "./find-match.ts";
import { regionsOf } from "./regions.ts";

export const FIND_LIMIT = 50;
/** Whole rows or columns a dependents query prints as hits, at most. */
const LINES = 100;

export interface FindContext {
  readonly doc: string;
  readonly draft: DraftRev;
}
export type FindResult =
  | { readonly ok: true; readonly output: FindOutput }
  | { readonly ok: false; readonly refusal: FindRefusal };

function output(
  input: SheetFindInput,
  ctx: FindContext,
  hits: readonly FindHit[],
  rest: Partial<FindOutput> & { total: number },
  model: WorkbookModel,
): FindOutput {
  const limit = input.limit ?? FIND_LIMIT;
  const listed = hits.slice(0, limit);
  const regions = new Map<string, FindOutput["columnFormulas"][number]>();
  for (const h of listed) {
    const sheet = model.sheets.find((s) => s.name === h.sheet);
    if (sheet === undefined || h.region === null) continue;
    const region = regionsOf(sheet, model).find(
      (r) => r.source !== "form" && formatA1(r.range, null) === h.region,
    );
    if (region !== undefined) {
      const line = columnFormulaLine(sheet, region);
      regions.set(line.region, line);
    }
  }
  return {
    doc: ctx.doc,
    draft: ctx.draft,
    query: input.query,
    sheets: input.sheet ?? "every sheet",
    hits: listed,
    groups: rest.groups ?? [],
    columnFormulas: [...regions.values()],
    kept: rest.kept ?? [],
    total: rest.total,
    limit,
    notSearched: notSearched(model, input),
  };
}

function references(
  model: WorkbookModel,
  input: SheetFindInput,
  ctx: FindContext,
  q: FindQuery,
): FindResult {
  const text = q.dependents ?? q.precedents ?? "";
  const at = addressOf(model, text, input.sheet);
  if (!at.ok) return { ok: false, refusal: at.refusal };
  const { range, whole } = at;
  if (q.precedents !== undefined) {
    const groups = precedentsOf(model, range);
    return { ok: true, output: output(input, ctx, [], { groups, total: groups.length }, model) };
  }
  const sheet = model.sheets.find((s) => s.key === range.sheet);
  const lines: FindHit[] = [];
  if (sheet !== undefined && whole === "rows")
    for (let r = range.top; r <= Math.min(range.bottom, range.top + LINES - 1); r++)
      lines.push(lineHit(model, sheet, r));
  if (sheet !== undefined && whole === "cols")
    for (let c = range.left; c <= Math.min(range.right, range.left + LINES - 1); c++)
      lines.push(columnHit(model, sheet, c));
  const readers = dependentsOf(model, range);
  const kept = model.kept
    .filter((k) =>
      k.reads.some(
        (a) =>
          a.sheet === range.sheet &&
          a.range.top <= range.bottom &&
          a.range.bottom >= range.top &&
          a.range.left <= range.right &&
          a.range.right >= range.left,
      ),
    )
    .map((k) => k.description);
  const groups = byPattern(model, readers);
  return {
    ok: true,
    output: output(
      input,
      ctx,
      lines,
      { groups, kept, total: lines.length + readers.length + kept.length },
      model,
    ),
  };
}

export function findCells(
  model: WorkbookModel,
  input: SheetFindInput,
  ctx: FindContext,
): FindResult {
  const q = input.query;
  const kind = kindOf(q);
  if (kind === null)
    return {
      ok: false,
      refusal: {
        code: "invalid_input",
        issues: [
          {
            path: "query",
            problem: "names no kind, or more than one",
            expected:
              "exactly one of text, anyText, number, formula, error, departures, dependents and precedents",
            didYouMean: null,
          },
        ],
      },
    };
  if (kind === "dependents" || kind === "precedents") return references(model, input, ctx, q);
  const scope = scopeOf(model, input);
  if (!scope.ok) return { ok: false, refusal: scope.refusal };
  const matches = matchCells(model, scope.sheets, q, kind);
  if (kind === "formula") {
    const groups = byPattern(
      model,
      matches.map((m) => m.cell.at),
    );
    return { ok: true, output: output(input, ctx, [], { groups, total: matches.length }, model) };
  }
  const hits = matches
    .slice(0, input.limit ?? FIND_LIMIT)
    .map((m) => cellHit(model, m.sheet, m.cell, m.mark));
  return { ok: true, output: output(input, ctx, hits, { total: matches.length }, model) };
}
