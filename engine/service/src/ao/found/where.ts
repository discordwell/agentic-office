// Where a workbook's fault is put right, as its words name it: in the files of its folder after a save, and in the
// workbook itself for one that something else than ao changed, which has no folder.
import { IN_FOLDER, type Ways } from "../xlsx/index.ts";
import { sheetPath } from "../../folder/xlsx/index.ts";

export interface Where extends Ways {
  /** Before what to write into a sheet's cells. */
  readonly sheet: (name: string) => string;
  /** The sheet a list stands on, after the words that told of it. */
  readonly list: (name: string) => string;
  /** What took something out of the workbook. */
  readonly by: string;
  readonly chart: string;
  /** After the mend of an error that others read. */
  readonly stood: string;
  /** After a look to give. */
  readonly look: string;
}

export const FOLDER: Where = {
  sheet: (name) => `In ${sheetPath(name)} `,
  list: () => "that sheet",
  by: "a save",
  ...IN_FOLDER,
  stood: "",
  chart: "Give it an `at` clear of them on its line in charts.md",
  look: ", in format.md",
};
