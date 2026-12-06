// sheet.find's result: each hit with its whole row, so a write needs no read. X-A renders `row` and the region's
// column formulas, X-B renders `cells`.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";
import type { DraftRev } from "@agentic-office/types";
import { DraftRevSchema } from "../schemas.ts";
import { FindQuerySchema, type FindQuery } from "../tools/sheet-inputs.ts";
import { RowLineSchema, ShownCellSchema, type RowLine, type ShownCell } from "./projection.ts";

export interface FindHit {
  readonly at: string;
  readonly sheet: string;
  readonly region: string | null;
  readonly label: string | null;
  readonly header: string | null;
  readonly row: RowLine;
  readonly cells: readonly ShownCell[];
}
export interface FindOutput {
  readonly doc: string;
  readonly draft: DraftRev;
  readonly query: FindQuery;
  readonly sheets: string;
  /** Up to `limit`. */
  readonly hits: readonly FindHit[];
  /** Formula, dependents and precedents hits, by pattern. */
  readonly groups: readonly {
    readonly range: string;
    readonly formula: string;
    readonly cells: number;
  }[];
  /** Printed by X-A only. */
  readonly columnFormulas: readonly { readonly region: string; readonly line: string }[];
  /** Kept parts that read the queried range. */
  readonly kept: readonly string[];
  readonly total: number;
  readonly limit: number;
  readonly notSearched: readonly string[];
}

const count = z.number().int().min(0);
export const FindHitSchema: Schema<FindHit> = z.strictObject({
  at: z.string(),
  sheet: z.string(),
  region: z.nullable(z.string()),
  label: z.nullable(z.string()),
  header: z.nullable(z.string()),
  row: RowLineSchema,
  cells: z.array(ShownCellSchema),
});
export const FindOutputSchema: Schema<FindOutput> = z.strictObject({
  doc: z.string(),
  draft: DraftRevSchema,
  query: FindQuerySchema,
  sheets: z.string(),
  hits: z.array(FindHitSchema),
  groups: z.array(z.strictObject({ range: z.string(), formula: z.string(), cells: count })),
  columnFormulas: z.array(z.strictObject({ region: z.string(), line: z.string() })),
  kept: z.array(z.string()),
  total: count,
  limit: z.number().int().min(1),
  notSearched: z.array(z.string()),
});
