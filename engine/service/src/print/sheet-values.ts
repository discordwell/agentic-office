// The values a workbook stores, written in place of the formulas LibreOffice cannot be trusted with, in the copy it
// draws. LibreOffice draws a formula's stored value where it reads one, but works out every array formula itself, and
// every text formula of a file that does not say Excel saved it; one that calls a function it lacks then shows as
// #NAME? where the file stores 4. Such a cell is handed over as its value alone. The file itself is never changed.
import { FUNCTION_CATALOG, type CellValue, type ErrorValue, type OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { rewriteCell } from "../core/calc/index.ts";
import { partXml, type PartEdit } from "../core/opc/index.ts";
import { groupMembers } from "../core/sheet-write/index.ts";
import type { CellModel, FormulaInfo, SheetModel, WorkbookModel } from "../core/sml/index.ts";
import { escapeText, spliceXml, type XmlSplice } from "../core/xml/index.ts";

/** Excel's functions that LibreOffice 24.2 draws as #NAME? (each asked of it in a cell of its own). */
const LACKED: ReadonlySet<string> = new Set(
  [
    "ARRAYTOTEXT BAHTTEXT BINOM.DIST.RANGE BYCOL BYROW CALL CHOOSECOLS CHOOSEROWS CUBEKPIMEMBER CUBEMEMBER",
    "CUBEMEMBERPROPERTY CUBERANKEDMEMBER CUBESET CUBESETCOUNT CUBEVALUE DBCS DETECTLANGUAGE DROP ECMA.CEILING EXPAND",
    "FILTER GROUPBY HSTACK IMAGE IMCOSH IMCOT IMCSC IMCSCH IMSEC IMSECH IMSINH IMTAN ISO.CEILING ISOMITTED LAMBDA LET",
    "MAKEARRAY MAP NETWORKDAYS.INTL PERCENTOF PHONETIC PIVOTBY RANDARRAY REDUCE REGEXEXTRACT REGEXREPLACE REGEXTEST",
    "REGISTER.ID RTD SCAN SEQUENCE SORT SORTBY STOCKHISTORY TAKE TEXTAFTER TEXTBEFORE TEXTSPLIT TOCOL TOROW TRANSLATE",
    "TRIMRANGE UNIQUE VALUETOTEXT VSTACK WORKDAY.INTL WRAPCOLS WRAPROWS XLOOKUP XMATCH",
  ].flatMap((line) => line.split(" ")),
);
/** The operators @ and # as a file writes them, which no function's name shows. */
const OPERATOR = /\b_xlfn\.(?:SINGLE|ANCHORARRAY)\(/iu;
const ARRAYS: ReadonlySet<string> = new Set(["array", "dynamic_array", "data_table"]);

/** The functions a formula calls that LibreOffice lacks, an add-in's or a workbook's own among them. */
export const lackedOf = (f: FormulaInfo): string[] => [
  ...new Set(f.functions.filter((n) => LACKED.has(n) || !FUNCTION_CATALOG.functions.has(n))),
];
const beyondIt = (f: FormulaInfo): boolean => OPERATOR.test(f.stored) || lackedOf(f).length > 0;

/** The cells whose stored value is drawn: those of an array, and those whose formula LibreOffice cannot work out. */
export function storedCells(model: WorkbookModel): CellModel[] {
  return model.sheets.flatMap((s) =>
    s.cells.rowNumbers().flatMap((r) =>
      s.cells.row(r).filter((c) => {
        const f = c.formula;
        if (f === null || c.cached === null) return false;
        return beyondIt(f) || (ARRAYS.has(f.storage) && f.volatile !== "environment");
      }),
    ),
  );
}

/** The errors a cell's stored value may be that LibreOffice does not read. */
const UNREAD: ReadonlySet<ErrorValue> = new Set(["#SPILL!", "#CALC!", "#GETTING_DATA"]);
const drawnAs = (v: CellValue): CellValue =>
  v.kind === "error" && UNREAD.has(v.e) ? { kind: "text", s: v.e } : v;

const FORMULA = /<((?:[\w.-]+:)?)f\b[^>]*?(?:\/>|>[\s\S]*?<\/\1f>)/u;
/** The marks of a dynamic array and of a rich value, which stand for more than the value. */
const MARKS = /\s+[cv]m\s*=\s*(?:"[^"]*"|'[^']*')/gu;

/** The cell's element holding its stored value alone. */
function valueAlone(element: string, value: CellValue): string {
  const head = element.indexOf(">") + 1;
  const bare = element.slice(0, head).replace(MARKS, "") + element.slice(head).replace(FORMULA, "");
  return rewriteCell(bare, drawnAs(value));
}

/** The cell's element with its own formula in place of its share of a group's. */
const withOwn = (element: string, f: FormulaInfo): string =>
  element.replace(FORMULA, (_, p: string) => `<${p}f>${escapeText(f.stored)}</${p}f>`);

function sheetSplices(text: string, sheet: SheetModel, cells: readonly CellModel[]): XmlSplice[] {
  const key = (c: CellModel): string => `${c.at.row},${c.at.col}`;
  const keys = new Set(cells.map(key));
  const at = (c: CellModel): { from: number; to: number } => {
    const { start, end } = sheet.cells.srcOf(c);
    return { from: start, to: end };
  };
  const element = (c: CellModel): string => text.slice(at(c).from, at(c).to);
  // A group's formula stands in its first cell alone: one that keeps its formula is given its own.
  const left = groupMembers(sheet, keys).filter((c) => !keys.has(key(c)));
  return [
    ...cells.flatMap((c) =>
      c.cached === null ? [] : [{ ...at(c), text: valueAlone(element(c), c.cached) }],
    ),
    ...left.flatMap((c) =>
      c.formula === null || c.formula.stored === "" ? [] : [{ ...at(c), text: withOwn(element(c), c.formula) }],
    ),
  ].sort((a, b) => a.from - b.from);
}

/** The sheet parts with each of `cells` holding its stored value and no formula. */
export function storedEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  cells: readonly CellModel[],
): PartEdit[] {
  return model.sheets.flatMap((sheet) => {
    const own = cells.filter((c) => c.at.sheet === sheet.key);
    const part: PartName | null = sheet.part;
    const read = part === null || own.length === 0 ? undefined : partXml(doc, part);
    if (part === null || read === undefined || !read.ok) return [];
    return [{ part, text: spliceXml(read.xml.text, sheetSplices(read.xml.text, sheet, own)) }];
  });
}
