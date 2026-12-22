// Where a workbook's fault is put right, as its words name it: in the files of its folder after a save, and in the
// workbook itself for one that something else than ao changed, which has no folder.
import { onWidthsLine, type SetWidth } from "@agentic-office/service/ao/xlsx";
import { sheetPath } from "./layout.ts";

export interface Where {
  /** Before what to write into a sheet's cells. */
  readonly sheet: (name: string) => string;
  /** The sheet a list stands on, after the words that told of it. */
  readonly list: (name: string) => string;
  /** What took something out of the workbook. */
  readonly by: string;
  readonly width: SetWidth;
  readonly chart: string;
  /** After a look to give. */
  readonly look: string;
}

export const FOLDER: Where = {
  sheet: (name) => `In ${sheetPath(name)} `,
  list: () => "that sheet",
  by: "a save",
  width: onWidthsLine,
  chart: "Give it an `at` clear of them on its line in charts.md",
  look: ", in format.md",
};

export const WORKBOOK: Where = {
  sheet: () => "",
  list: (name) => `sheet "${name}"`,
  by: "the change",
  width: (letters) => `set that width on ${letters}`,
  chart: "Move it clear of them",
  look: "",
};
