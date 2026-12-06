// The workbook arms: an arm file's [domain.sheet] table and the switches it gives DocPolicy.sheetView and
// DocPolicy.sheetArm, which the workbook session reads. workbookTable is the engine's table, which createDocTools binds
// by name.
import { z } from "zod";
import type { Schema, ToolManifest } from "@agentic-office/tools";
import { WORKBOOK_CREATE } from "../tools/create.ts";
import { docFinish } from "../tools/finish.ts";
import { heldOutputs } from "../tools/held-outputs.ts";
import { DOC_TOOLS } from "../tools/index.ts";
import { SHEET_TOOLS, WORKBOOK_CHECK, WORKBOOK_REVERT } from "../tools/sheet-tools.ts";
import type { SheetViewSwitches } from "./projection.ts";

/** What DocPolicy.sheetArm returns, from the arm file. */
export interface SheetArmSwitches {
  /** false: wb-noclass. */
  readonly classes: boolean;
  /** wb-label. */
  readonly targets: "address" | "address_or_label";
  /** wb-expect-optional. */
  readonly expect: "required" | "optional";
  /** wb-finish. */
  readonly finishWithWrites: boolean;
  /** wb-batch. */
  readonly batchSentence: boolean;
  /** wb-script. */
  readonly script: boolean;
}
/** An arm file's [domain.sheet] table as smol-toml parses it. A missing key takes wb-xa's value. */
export interface SheetArmTable {
  readonly view: "x_a" | "x_b";
  readonly classes: "on" | "off";
  readonly targets: SheetArmSwitches["targets"];
  readonly expect: SheetArmSwitches["expect"];
  readonly finishWithWrites: boolean;
  readonly batchSentence: boolean;
  readonly script: boolean;
}

/** wb-xa's: what every caller that names no arm gets. */
export const CONTROL_SHEET_TABLE: SheetArmTable = {
  view: "x_a",
  classes: "on",
  targets: "address",
  expect: "required",
  finishWithWrites: false,
  batchSentence: false,
  script: false,
};
const KEYS = Object.keys(CONTROL_SHEET_TABLE) as (keyof SheetArmTable)[];

/** An unknown key is refused, and so is a table that differs from wb-xa in more than one key: an arm differs in one. */
export const SheetArmTableSchema: Schema<SheetArmTable> = z
  .strictObject({
    view: z.enum(["x_a", "x_b"]).default(CONTROL_SHEET_TABLE.view),
    classes: z.enum(["on", "off"]).default(CONTROL_SHEET_TABLE.classes),
    targets: z.enum(["address", "address_or_label"]).default(CONTROL_SHEET_TABLE.targets),
    expect: z.enum(["required", "optional"]).default(CONTROL_SHEET_TABLE.expect),
    finishWithWrites: z.boolean().default(CONTROL_SHEET_TABLE.finishWithWrites),
    batchSentence: z.boolean().default(CONTROL_SHEET_TABLE.batchSentence),
    script: z.boolean().default(CONTROL_SHEET_TABLE.script),
  })
  .refine((t) => KEYS.filter((k) => t[k] !== CONTROL_SHEET_TABLE[k]).length <= 1, {
    message: `at most one of ${KEYS.join(", ")} differs from wb-xa`,
  });

export function sheetSwitchesOf(t: SheetArmTable): {
  readonly view: SheetViewSwitches;
  readonly arm: SheetArmSwitches;
} {
  const classes = t.classes === "on";
  return {
    view: { view: t.view, classes },
    arm: {
      classes,
      targets: t.targets,
      expect: t.expect,
      finishWithWrites: t.finishWithWrites,
      batchSentence: t.batchSentence,
      script: t.script,
    },
  };
}

/** The formats a session that holds a workbook and no deck may hold; a deck's sets are DeckFormatSet. */
export type SheetFormatSet = "xlsx" | "docx+xlsx";

/**
 * The engine's table of a session that holds a workbook. Alone: the nine workbook tools, doc.revert, doc.check,
 * doc.finish and doc.create. Beside a Word file: the engine's Word table, the nine and one doc.finish.
 */
export function workbookTable(set: SheetFormatSet): readonly ToolManifest[] {
  if (set === "xlsx")
    return [...SHEET_TOOLS, WORKBOOK_REVERT, WORKBOOK_CHECK, docFinish, WORKBOOK_CREATE];
  return [
    ...DOC_TOOLS.filter((m) => m.name !== "doc.finish").map((m) =>
      heldOutputs(m, ["docx", "xlsx"]),
    ),
    ...SHEET_TOOLS,
    docFinish,
  ];
}
