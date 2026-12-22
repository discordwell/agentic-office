// Columns of one sheet that are too narrow, said once: a row of headings that a script wrote is cut off in every column
// alike, and one line that names each column with the width it needs is what puts them right. Of a long store to look
// things up in, only its headings: some of its texts are longer than their column as a matter of course.
import { regionsOf } from "@agentic-office/service/core/regions";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { parseA1 } from "@agentic-office/types";
import type { StillFault } from "../still-faults.ts";

/** Columns from which on they are one fault of their sheet. */
const MANY = 3;
/** Columns whose widths are named; past this many they are counted. */
const COLUMNS = 26;
/** Rows from which on a sheet is such a store. */
const STORE = 1000;
/** Cells named. */
const NAMED = 3;

const WIDTH = /^Width (\S+) shows .*?: set that width on (\w+)/u;
const SEEN: Readonly<Record<string, string>> = { cut: "show their text cut off by the next cell", hashes: "show ###, not their values" };

function gathered(fs: readonly StillFault[], seen: string): StillFault[] {
  const [first] = fs;
  if (first === undefined || fs.length < MANY) return [...fs];
  const cells = fs.flatMap((f) => f.watch?.cells ?? []);
  const widths = fs.map((f) => WIDTH.exec(f.fix) ?? []).map(([, width = "", column = ""], i) => `${i === 0 ? "column " : ""}${column} to ${width}`);
  const more = widths.length - COLUMNS;
  const sheet = /^sheet "[^"]*"/u.exec(first.at)?.[0] ?? first.at;
  return [
    {
      ...first,
      key: `${first.key} and ${fs.length - 1} more`,
      at: `${sheet}, ${cells.slice(0, NAMED).join(", ")}${cells.length > NAMED ? ` and ${cells.length - NAMED} more` : ""}`,
      seen,
      fix: `Set the width of ${widths.slice(0, COLUMNS).join(", ")}${more > 0 ? ` and so on for ${more} more` : ""}${first.watch?.kind === "cut" ? ", or wrap them" : ""}`,
    },
  ];
}

/** Whether a fault is of texts cut in a store and none of them its heading. */
function inStore(model: WorkbookModel, { watch }: StillFault): boolean {
  const sheet = watch?.kind === "cut" ? model.sheets.find((s) => String(s.key) === watch.sheet) : undefined;
  if (watch === undefined || sheet === undefined || sheet.cells.rowNumbers().length <= STORE) return false;
  const heads = headsOf(model, sheet);
  return !watch.cells.some((c) => {
    const at = parseA1(c);
    return at.ok && heads.has(at.range.top);
  });
}
/** The rows of a sheet's headings, the first that holds something among them. */
const headsOf = (model: WorkbookModel, sheet: SheetModel): ReadonlySet<number> =>
  new Set([sheet.cells.rowNumbers()[0] ?? 1, ...regionsOf(sheet, model).flatMap((r) => r.headerRow ?? [])]);

/** The faults with the narrow columns of each sheet as one, in the place of the first. */
export function columnsOnce(model: WorkbookModel, all: readonly StillFault[]): StillFault[] {
  const faults = all.filter((f) => !inStore(model, f));
  const kindOf = (f: StillFault): string => {
    const kind = f.watch?.kind ?? "";
    return SEEN[kind] !== undefined && WIDTH.test(f.fix) ? `${kind} ${f.watch?.sheet ?? ""}` : f.key;
  };
  return [...Map.groupBy(faults, kindOf).values()].flatMap((fs) => {
    const seen = SEEN[fs[0]?.watch?.kind ?? ""];
    return seen === undefined ? fs : gathered(fs, seen);
  });
}
