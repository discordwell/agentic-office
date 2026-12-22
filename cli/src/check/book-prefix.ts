// A newer function that a program wrote into a cell by the name a person types: the file has to hold it under a prefix
// (_xlfn.XLOOKUP), and Excel, which adds that itself where a person types the name, shows #NAME? for the bare one.
import { FUNCTION_CATALOG } from "@agentic-office/contracts";
import type { Finding } from "@agentic-office/service/ao/check";
import { areasOf } from "@agentic-office/service/ao/xlsx";
import { storedFormula, unprefixedIn } from "@agentic-office/service/core/formula";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import type { BookLook } from "./parts.ts";

/** Places named on a sheet, and the longest formula given whole. */
const PLACES = 3;
const LONG = 120;

interface Bare {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
  readonly stored: string;
  readonly names: readonly string[];
}

/** The cells whose formula calls a function by its bare name; none in a workbook with macros, where it may be one of its own, or for a name it defines. */
function bareIn(model: WorkbookModel): Bare[] {
  if (model.kept.some((k) => k.kind === "vba")) return [];
  const own = new Set(model.names.map((n) => n.name.toUpperCase()));
  return model.sheets.flatMap((sheet) =>
    sheet.cells.rowNumbers().flatMap((r) =>
      sheet.cells.row(r).flatMap((cell) => {
        const stored = cell.formula?.stored ?? "";
        const names = stored === "" ? [] : unprefixedIn(stored).filter((n) => !own.has(n));
        return names.length === 0 ? [] : [{ sheet, cell, stored, names }];
      }),
    ),
  );
}

/** Functions of the newer kind that come to one value where they are asked for one. */
const ONE = new Set(["XLOOKUP", "LET", "LAMBDA", "REDUCE"]);

/** Whether a cell's formula fills the cells under or beside it too, as FILTER's does, and is not stored as an array formula: Excel shows its first value alone then. */
function fills({ cell, stored }: Bare): boolean {
  const name = /^([A-Z][A-Z.]*)\(/iu.exec(stored)?.[1]?.toUpperCase() ?? "";
  return cell.formula?.storage === "plain" && !ONE.has(name) && FUNCTION_CATALOG.functions.get(name)?.result === "array";
}

const listed = (xs: readonly string[]): string => (xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);

/** `sheet "Costs", C3 to C9 and D4`. */
function placesOn(sheet: string, cells: readonly CellModel[]): string {
  const areas = areasOf(cells.map((c) => c.at)).map((a) => formatA1(a, null).replace(":", " to "));
  const more = areas.length - PLACES;
  return `sheet "${sheet}", ${more > 0 ? `${areas.slice(0, PLACES).join(", ")} and ${more} more` : listed(areas)}`;
}

/** One finding for the workbook, as one program wrote them all: where they stand, and the first as the file has to hold it. */
export function unprefixed({ was, now }: BookLook): Finding[] {
  const keyOf = (b: Bare): string => `${b.sheet.name}\n${b.cell.formula?.relative ?? ""}`;
  const had = new Set(was === null ? [] : bareIn(was.model).map(keyOf));
  const bare = bareIn(now.model).filter((b) => !had.has(keyOf(b)));
  const [first] = bare;
  if (first === undefined) return [];
  const names = [...new Set(bare.flatMap((b) => b.names))];
  const at = [...Map.groupBy(bare, (b) => b.sheet.name)].map(([sheet, on]) => placesOn(sheet, on.map((b) => b.cell)));
  const whole = storedFormula(first.stored);
  const held = whole.length <= LONG ? `=${whole}` : listed(first.names.map((n) => `${storedFormula(`${n}()`).slice(0, -1)}`));
  const [stand, them] = names.length === 1 ? ["stands", "it"] : ["stand", "them"];
  return [
    {
      key: `prefix ${names.join(" ")}`,
      at: at.join("; "),
      seen: `Excel shows #NAME?, as ${listed(names)} ${stand} in the file without the prefix that Excel knows ${them} by there`,
      fix: `Write ${bare.length === 1 ? "it" : "each"} in the file with its prefix, ${bare.length === 1 ? "" : "the first "}as ${held}${fills(first) ? ", an array formula over all the cells it fills" : ""}`,
      rank: 1,
    },
  ];
}
