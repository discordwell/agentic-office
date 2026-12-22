// What a workbook's cells and names point at and the file does not hold, so that a cell shows empty or as an error, a
// colour rule shows nothing, or LibreOffice opens nothing. Each is said for what shows, seen in LibreOffice, and none for
// what Excel would make of it as it opens the file; what Excel was seen to refuse is book-refused.ts and -lists.ts.
import type { OpenDocument, SheetStatement } from "@agentic-office/contracts";
import { formatA1 } from "@agentic-office/types";
import { attribute } from "../../core/index.ts";
import { tokenizeFormula } from "../../core/formula/index.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { kids, partsOf } from "./book-refused.ts";
import type { BookRead } from "./book-things.ts";
import { cut, some, type Finding } from "./things.ts";

const at = (s: SheetModel, cells: readonly string[]): string => `sheet "${s.name}"${cells.length === 0 ? "" : `, ${some(cells)}`}`;

interface Past {
  readonly s: SheetModel;
  readonly what: "dxf" | "formula";
  readonly cell: string;
  readonly value: number;
}

const count = (n: number, thing: string): string => `${n} ${thing}${n === 1 ? "" : "s"}`;

/** What each kind of cell that points past the end shows, and what mends it. `n`: how many; `number`: the first's. */
const PAST: Readonly<Record<Past["what"], (m: WorkbookModel, n: number, number: number) => Pick<Finding, "seen" | "fix">>> = {
  dxf: (m, n, number) => ({
    seen: `${n === 1 ? "a colour rule of it changes" : `${n} colour rules of it change`} no look: the workbook holds ${count(m.styles.dxfs, "look")} for rules, and ${n === 1 ? "it names" : "the first names"} number ${number}, counted from 0`,
    fix: `Give ${n === 1 ? "the rule" : "each rule"} a look that is there`,
  }),
  formula: (_, n, number) => ({
    seen: `${n === 1 ? "it has no formula and shows" : "they have no formula and show"} empty in LibreOffice: ${n === 1 ? "it shares one," : "each shares one, the first"} si="${number}", that no cell of the sheet holds`,
    fix: `Write ${n === 1 ? "its formula in it" : "each its formula"}`,
  }),
};

/** Cells that share a formula no cell holds, and colour rules of a look past the last. */
function pastEnd(model: WorkbookModel, statements: readonly SheetStatement[]): Finding[] {
  const all = statements.flatMap((x): Past[] => {
    const s = "part" in x ? model.sheets.find((sheet) => sheet.part === x.part) : undefined;
    if (s === undefined) return [];
    if (x.kind === "package.shared_formula_orphan") return [{ s, what: "formula", cell: x.at, value: x.si }];
    return x.kind === "package.index_out_of_range" && x.index === "dxf" ? [{ s, what: x.index, cell: x.at, value: x.value }] : [];
  });
  return [...Map.groupBy(all, (x) => `${x.what} ${x.s.name}`)].flatMap(([key, xs]): Finding[] => {
    const [first] = xs;
    if (first === undefined) return [];
    return [{ key: `past end ${key}`, at: at(first.s, first.what === "dxf" ? [] : xs.map((x) => x.cell)), ...PAST[first.what](model, xs.length, first.value), rank: 1 }];
  });
}

/** Formulas with semicolons, as a spreadsheet shows them in some languages and no file holds them. */
function semicolons(s: SheetModel): Finding[] {
  const cells = s.cells.rowNumbers().flatMap((row) =>
    s.cells.row(row).filter(({ formula: f }) => {
      if (f === null || f.parsed || f.stored === "" || f.storage === "shared_follower") return false;
      const read = tokenizeFormula(f.stored);
      return !read.ok && read.why === "a ; outside an array";
    }),
  );
  const [first] = cells;
  if (first === undefined) return [];
  const a1 = cells.map((c) => formatA1({ top: c.at.row, bottom: c.at.row, left: c.at.col, right: c.at.col }, null));
  return [
    {
      ...{ key: `semicolons ${s.name}`, at: at(s, a1), rank: 1 },
      seen: `a formula there parts its arguments with ;, \`=${cut(first.formula?.stored ?? "", 80)}\`, and LibreOffice shows Err:508 for it`,
      fix: "Write it with commas, as a file holds a formula in every language",
    },
  ];
}

/** Names of a sheet past the last, for which LibreOffice opens nothing of the file. */
const names = (doc: OpenDocument, model: WorkbookModel): Finding[] =>
  partsOf(doc, /(?:sheet|template)\.(?:main|macroEnabled\.main)\+xml$/u).flatMap(({ t }) => {
    const lost = kids(t, t.root, "definedNames").flatMap((l) => kids(t, l, "definedName")).filter((n) => Number(attribute(t, n, "localSheetId") ?? 0) >= model.sheets.length);
    const [first] = lost;
    if (first === undefined) return [];
    const one = lost.length === 1;
    return [
      {
        ...{ key: "names of no sheet", at: "the workbook's names", rank: 0 },
        seen: `LibreOffice does not open this file as it is: ${some(lost.map((n) => `"${attribute(t, n, "name") ?? ""}"`))} ${one ? "is" : "are"} of a sheet that is not there, ${one ? "" : "the first "}localSheetId="${attribute(t, first, "localSheetId") ?? ""}", counted from 0`,
        fix: `Give ${one ? "it" : "each"} the number of its sheet, or take localSheetId off`,
      },
    ];
  });

/** `all`: what checks/sheet-package.ts says of the workbook. */
export const missedIn = (read: BookRead, all: readonly SheetStatement[]): Finding[] => [...names(read.doc, read.model), ...pastEnd(read.model, all), ...read.model.sheets.flatMap(semicolons)];
