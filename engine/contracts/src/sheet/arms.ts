// The workbook arms: an arm file's [domain.sheet] table and the switches it gives DocPolicy.sheetView and
// DocPolicy.sheetArm, which the workbook session reads. WORKBOOK_TABLE is the engine's table.
import type { ToolManifest } from "@agentic-office/tools";
import { WORKBOOK_CREATE } from "../tools/create.ts";
import { docFinish } from "../tools/finish.ts";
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

/** The engine's table of a workbook session: the nine workbook tools, doc.revert, doc.check, doc.finish and doc.create. */
export const WORKBOOK_TABLE: readonly ToolManifest[] = [
  ...SHEET_TOOLS,
  WORKBOOK_REVERT,
  WORKBOOK_CHECK,
  docFinish,
  WORKBOOK_CREATE,
];
