// What the formulas that make addresses read, kept by the workbook it was worked out for (made-reads.ts).
import type { CellAt, RangeAt } from "@agentic-office/types";
import type { WorkbookModel } from "../sml/index.ts";

/** What a formula reads by the addresses it makes. */
export interface MadeReads {
  readonly ranges: readonly RangeAt[];
  /** It says its place outside them too. */
  readonly saysPlace: boolean;
}
/** The formulas of a workbook that make addresses, and by their cells what each of them reads that could be told. */
export interface Told {
  readonly making: readonly CellAt[];
  readonly reads: ReadonlyMap<string, MadeReads>;
}
const TOLD = new WeakMap<WorkbookModel, Told>();

export const toldOf = (model: WorkbookModel): Told | undefined => TOLD.get(model);
export const tell = (model: WorkbookModel, told: Told): void => void TOLD.set(model, told);

/** The workbook, which is a part of another or that one in other words, with what was told of that one. */
export function toldAs(model: WorkbookModel, of: WorkbookModel): WorkbookModel {
  const told = TOLD.get(of);
  if (told !== undefined && model !== of) TOLD.set(model, told);
  return model;
}
