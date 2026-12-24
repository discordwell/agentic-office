// A drop-down that offers nothing and a colour rule that never colours, as a program wrote them: choices typed out
// without the double quotes that make them a list, a text to compare with given as if it were a name, and a sheet or a
// name the workbook has not. Nothing on the sheet shows any of it.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { whyNot } from "@agentic-office/service/ao/xlsx";
import { unreadBy } from "@agentic-office/service/core/sheet-ops";
import type { ConditionalFormat, SheetModel, Validation, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1 } from "@agentic-office/types";
import type { BookLook } from "./parts.ts";

type Why = ReturnType<typeof unreadBy>[number];

const LONG = 60;
const cut = (f: string): string => (f.length > LONG ? `${f.slice(0, LONG - 1)}…` : f);
const at = (sheet: string, ranges: Validation["at"]): string => `sheet "${sheet}", ${ranges.map((r) => formatA1(r, null)).join(", ")}`;

/** What a rule reads that is not there, and the way to mend it; null for a reason that keeps no rule from working. */
function wants(why: Why): { readonly seen: string; readonly fix: string } | null {
  switch (why.code) {
    case "name_unknown":
      return { seen: `reads the name ${why.name}, which the workbook has not`, fix: `Put it in double quotes where the text ${why.name} is meant, or name the cells it stands for` };
    case "sheet_not_found":
      return { seen: `reads the sheet ${why.sheet}, which the workbook has not`, fix: "Name a sheet that is there" };
    case "function_unknown":
      return { seen: `calls the function ${why.name}, which Excel has not`, fix: "Write it with the functions Excel has" };
    case "formula_invalid":
      return { seen: `holds no formula: ${whyNot({ ...why, formula: cut(why.formula) })}`, fix: "Mend the formula" };
    default:
      return null;
  }
}

/** Choices typed out as `open,paid,late`: a list only within double quotes, which the file holds too. */
const isBare = (v: Validation): boolean => v.type === "list" && v.listValues === null && /^=?[^"!$:()[\]]*,[^"!$:()[\]]*$/u.test(v.formula1);

function dropDowns(sheet: SheetModel, model: WorkbookModel, name: string): Finding[] {
  return sheet.validations.flatMap((v): Finding[] => {
    const place = at(name, v.at);
    if (isBare(v)) {
      const choices = v.formula1.replace(/^=/u, "");
      return [{ key: `unread choices ${place}`, at: place, seen: `the choices of its drop-down, ${cut(choices)}, stand in the file without double quotes, so it offers none`, fix: `Write them as "${cut(choices)}", with the quotes in the file`, rank: 2 }];
    }
    if (v.type === "any") return [];
    const [why] = [v.formula1, v.formula2 ?? ""].flatMap((f) => (f === "" ? [] : unreadBy(f, sheet, model)));
    const said = why === undefined ? null : wants(why);
    const [what, so] = v.type === "list" ? ["its drop-down", "it offers no choice"] : ["its rule for what may be typed", "it holds nobody to it"];
    return said === null ? [] : [{ key: `unread choices ${place}`, at: place, seen: `${what} ${said.seen}, so ${so}`, fix: said.fix, rank: 2 }];
  });
}

const colours = (sheet: SheetModel, model: WorkbookModel, name: string): Finding[] =>
  sheet.conditional.flatMap((c: ConditionalFormat) =>
    c.rules.flatMap((r): Finding[] => {
      const [why] = r.formulas.flatMap((f) => (f === "" ? [] : unreadBy(f, sheet, model)));
      const said = why === undefined ? null : wants(why);
      const place = at(name, c.at);
      return said === null ? [] : [{ key: `unread colours ${place} ${r.formulas.join(" ")}`, at: place, seen: `its colour rule ${said.seen}, so it colours nothing`, fix: said.fix, rank: 2 }];
    }),
  );

/** Those that the workbook did not hold before, a sheet of another name now being the one it was. */
export function unreadRules({ was, now }: BookLook): Finding[] {
  const names = was === null ? null : sheetsNow(was.model, now.model);
  const allIn = (model: WorkbookModel): Finding[] =>
    model.sheets.flatMap((s) => {
      const name = names?.get(s)?.name ?? s.name;
      return [...dropDowns(s, model, name), ...colours(s, model, name)];
    });
  const had = new Set(was === null ? [] : allIn(was.model).map((f) => f.key));
  return allIn(now.model).filter((f) => !had.has(f.key));
}
