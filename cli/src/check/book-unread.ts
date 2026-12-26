// A formula a program wrote that is none, a bracket left open or an argument missing, and one that calls a function or a
// name that neither Excel nor the workbook has. No value stands beside either in the file, and ao works none out, so
// nothing else would say it. What Excel does with a file that holds the first nobody has seen, so no line says it.
import type { Finding } from "@agentic-office/service/ao/check";
import { whyNot } from "@agentic-office/service/ao/xlsx";
import { unreadBy } from "@agentic-office/service/core/sheet-ops";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { cellsOn } from "./book-places.ts";
import { isWords } from "./book-words-formula.ts";
import type { BookLook } from "./parts.ts";

type Why = ReturnType<typeof unreadBy>[number];
interface Unread {
  readonly sheet: SheetModel;
  readonly cell: CellModel;
  readonly why: Why;
}
interface Unparsed extends Unread {
  readonly why: Extract<Why, { readonly code: "formula_invalid" }>;
}

/** The longest formula given whole. */
const LONG = 90;
const cut = (f: string): string => (f.length > LONG ? `${f.slice(0, LONG - 1)}…` : f);

/** Said of its sheet as a whole, with the way to write each. */
const SEMICOLON = "a ; outside an array";

const keyOf = ({ sheet, cell }: Unread): string => `${sheet.name}\n${cell.formula?.relative ?? ""}`;

/** Whether no program worked a cell's formula out: it holds no value, or the 0 that one program writes for each. */
function unworked(model: WorkbookModel): (c: CellModel) => boolean {
  const isNought = (c: CellModel): boolean => c.cached?.kind === "number" && c.cached.n === 0;
  const all = model.sheets.every((s) => s.cells.rowNumbers().every((r) => s.cells.row(r).every((c) => c.formula === null || c.cached === null || isNought(c))));
  return (c) => c.cached === null || (all && isNought(c));
}

/** What Excel does not read of the formulas that `asked` takes in; a function may be a macro's, in a workbook with some, or another file's, an add-in's as `[1]!RATE`. */
function unreadIn(model: WorkbookModel, asked: (c: CellModel) => boolean): Unread[] {
  const macros = model.kept.some((k) => k.kind === "vba");
  const passed = (why: Why): boolean =>
    why.code === "formula_invalid" ? why.problem === SEMICOLON : why.code === "function_unknown" ? macros || why.name.includes("!") : why.code !== "name_unknown";
  return model.sheets.flatMap((sheet) =>
    sheet.cells.rowNumbers().flatMap((r) =>
      sheet.cells.row(r).flatMap((cell) => {
        const stored = cell.formula?.stored ?? "";
        return stored === "" || !asked(cell) || isWords(model, cell) ? [] : unreadBy(stored, sheet, model).flatMap((why) => (passed(why) ? [] : [{ sheet, cell, why }]));
      }),
    ),
  );
}

const cellsOf = (found: readonly Unread[]): string =>
  [...Map.groupBy(found, (u) => u.sheet.name)].map(([sheet, on]) => cellsOn(sheet, new Set(on.map((u) => u.cell.at)))).join("; ");

/** Formulas Excel cannot read, in one line with the reason of the first. */
function unparsed(found: readonly Unread[]): Finding[] {
  const those = found.filter((u): u is Unparsed => u.why.code === "formula_invalid");
  const [first] = those;
  if (first === undefined) return [];
  const one = those.length === 1;
  const said = whyNot({ ...first.why, formula: cut(first.why.formula) });
  return [
    {
      key: `unread formula ${cellsOf(those)}`,
      at: cellsOf(those),
      seen: `${one ? "" : "the first of them, "}${said}`,
      fix: `Mend the ${one ? "formula" : "formulas"}`,
      rank: 1,
    },
  ];
}

const either = (xs: readonly string[]): string => (xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} or ${xs.at(-1) ?? ""}`);

/** Functions or names that nobody has, in one line. */
function unknown(found: readonly Unread[], code: "function_unknown" | "name_unknown"): Finding[] {
  const those = found.filter((u) => u.why.code === code);
  if (those.length === 0) return [];
  const names = [...new Set(those.flatMap(({ why }) => (why.code === code ? [why.name] : [])))];
  const [it, each] = names.length === 1 ? ["it stands", "it"] : ["they stand", "each"];
  const isFunction = code === "function_unknown";
  return [
    {
      key: `unknown name ${names.join(" ")}`,
      at: cellsOf(those),
      seen: `Excel shows #NAME?, as ${isFunction ? "it has no function" : "the workbook has no name or table"} ${either(names)}`,
      fix: isFunction ? "Write it with the functions Excel has" : `Name the cells ${it} for, or put ${each} in double quotes where a text is meant`,
      rank: 1,
    },
  ];
}

export function unreadFormulas({ was, now }: BookLook): Finding[] {
  const had = new Set(was === null ? [] : unreadIn(was.model, () => true).map(keyOf));
  const found = unreadIn(now.model, unworked(now.model)).filter((u) => !had.has(keyOf(u)));
  return [...unparsed(found), ...unknown(found, "function_unknown"), ...unknown(found, "name_unknown")];
}
