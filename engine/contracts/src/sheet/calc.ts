// The recalculation seam. runtime/src/calc/ironcalc.ts is the one Calculator; core/calc writes the package it
// evaluates from the model, never from the person's file.
import type { Area, SheetKey } from "@agentic-office/types";
import type { CellValue } from "./model-values.ts";

export interface CalcPackage {
  readonly bytes: Uint8Array;
  readonly sheets: readonly { readonly key: SheetKey; readonly name: string }[];
  readonly formulaCells: number;
}
export type EngineValue = CellValue | { readonly kind: "blank" };
export type CalcOutcome =
  | {
      readonly ok: true;
      readonly ms: number;
      /** Key "sheetKey!A1": formula cells and spill members. */
      readonly values: ReadonlyMap<string, EngineValue>;
      /** Each cell to the function or feature the engine lacks. */
      readonly unsupported: ReadonlyMap<string, string>;
      readonly circular: readonly string[];
      /** The cells the answer of each formula that may fill several lies over, by the formula's key. */
      readonly spills?: ReadonlyMap<string, Area>;
    }
  | {
      readonly ok: false;
      readonly why: "deadline" | "load_failed" | "engine_fault";
      readonly detail: string;
      readonly ms: number;
    };
export interface Calculator {
  readonly engine: { readonly name: string; readonly version: string };
  evaluate(pkg: CalcPackage, deadlineMs: number): Promise<CalcOutcome>;
}

/** 3,000 ms per batch and 10,000 ms at open. */
export const CALC_DEADLINES: { readonly batchMs: number; readonly openMs: number } = {
  batchMs: 3_000,
  openMs: 10_000,
};

/** One evaluation's deadline: the host's (DocPolicy.calcDeadlineMs), given the standard one. */
export const calcDeadlineOf = (
  policy: { readonly calcDeadlineMs?: (standard: number) => number },
  standard: number,
): number => policy.calcDeadlineMs?.(standard) ?? standard;

/** A cell that fits several takes the first in this order. */
export const TRUST_ORDER = [
  "not_checked",
  "external",
  "unsupported",
  // By the values the formula read, as a branch it takes, an empty cell or a list out of order: others may not leave it.
  "left_for_excel",
  "risky_feature",
  "volatile_env",
  "no_cache",
  "disagrees",
  "agrees",
] as const;
export type Trust = (typeof TRUST_ORDER)[number];
/** Per formula cell of the base, key "sheetKey!A1". */
export type TrustMap = ReadonlyMap<string, Trust>;
