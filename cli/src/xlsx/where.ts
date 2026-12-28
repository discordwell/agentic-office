// Where a workbook's fault is put right, as its words name it: in the files of its folder after a save, and in the
// workbook itself for one that something else than ao changed, which has no folder.
import { IN_FOLDER, type ColumnRun, type Ways } from "@agentic-office/service/ao/xlsx";
import { columnLetters } from "@agentic-office/types";
import { sheetPath } from "@agentic-office/service/folder/xlsx";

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

const eachColumn = ({ first, last, width }: ColumnRun): string[] =>
  Array.from({ length: last - first + 1 }, (_, k) => `${columnLetters(first + k)} to ${width}`);

export const FOLDER: Where = {
  sheet: (name) => `In ${sheetPath(name)} `,
  list: () => "that sheet",
  by: "a save",
  ...IN_FOLDER,
  stood: "",
  chart: "Give it an `at` clear of them on its line in charts.md",
  look: ", in format.md",
};

export const WORKBOOK: Where = {
  sheet: () => "",
  list: (name) => `sheet "${name}"`,
  by: "the change",
  width: (letters) => `set that width on ${letters}`,
  widths: (runs) => `set the width of column ${runs.flatMap(eachColumn).join(", ")}`,
  fitsMerged: false,
  pagesWide: (pages) =>
    `set the sheet to ${pages === 1 ? "one page" : `${pages} pages`} wide (openpyxl: sheet_properties.pageSetUpPr.fitToPage = True, ${pages === 1 ? "" : `page_setup.fitToWidth = ${pages}, `}page_setup.fitToHeight = 0)`,
  stood: ", or say in your reply that it stood so before",
  chart: "Move it clear of them",
  look: "",
};
