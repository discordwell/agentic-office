// Negative figures of one column in two forms, "($96,389)" in the rows and "-$250,088" in the total under them, as a script
// that gives its rows one format and its totals another leaves them.
import { sheetsNow, type Finding } from "@agentic-office/service/ao/check";
import { shownText } from "@agentic-office/service/core/regions";
import type { CellModel, SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { blocksOf, codeOf, oldOf } from "./book-columns.ts";
import { cellsOn, listed } from "./book-places.ts";
import type { BookLook } from "./parts.ts";

/** The others of a column that show how it writes a negative figure. */
const OTHERS = 2;

interface Negative {
  readonly cell: CellModel;
  readonly shown: string;
  readonly brackets: boolean;
  /** What stands about its digits, "$" or "%": figures of two kinds have forms of their own. */
  readonly unit: string;
}

function negativeOf(model: WorkbookModel, cell: CellModel): Negative | null {
  const v = cell.input.kind === "number" ? cell.input : cell.cached;
  if (v?.kind !== "number" || v.n >= 0) return null;
  // "+30" and "-45" show a change, beside whatever the column's other figures are.
  if (/^(?:\[[^\]]*\])*"?\+/u.test(codeOf(model, cell))) return null;
  const shown = shownText(cell, model).shown.trim();
  const [brackets, minus] = [/^\(.*\)$/u.test(shown), /^[^\d(]*[-−]/u.test(shown)];
  return brackets === minus || !/\d/u.test(shown) ? null : { cell, shown, brackets, unit: shown.replace(/[\s\d.,'’()−-]/gu, "") };
}

interface Two {
  readonly odd: readonly Negative[];
  readonly other: Negative;
}

function twoForms(model: WorkbookModel, all: readonly Negative[], isNew: (n: Negative) => boolean): Two[] {
  const [some, rest] = [all.filter((n) => n.brackets), all.filter((n) => !n.brackets)];
  const [odd, others] = some.length > rest.length ? [rest, some] : [some, rest];
  const [other] = others;
  if (odd.length === 0 || other === undefined || others.length < OTHERS || others.length === odd.length) return [];
  if (new Set(others.map((n) => codeOf(model, n.cell))).size > 1 || !(odd.some(isNew) || others.every(isNew))) return [];
  return [{ odd, other }];
}

export function minusForms({ was, now }: BookLook): Finding[] {
  const olds = new Map(was === null ? [] : [...sheetsNow(was.model, now.model)].map(([old, sheet]) => [sheet, old] as const));
  return now.model.sheets.flatMap((sheet: SheetModel): Finding[] => {
    const negatives = sheet.cells.rowNumbers().flatMap((r) => sheet.cells.row(r).flatMap((c) => negativeOf(now.model, c) ?? []));
    if (!negatives.some((n) => n.brackets) || negatives.every((n) => n.brackets)) return [];
    const old = olds.get(sheet);
    const twin = old === undefined ? null : oldOf(old, sheet);
    const isNew = ({ cell, brackets }: Negative): boolean => {
      const stood = twin?.(cell);
      return stood === undefined || was === null || negativeOf(was.model, stood)?.brackets !== brackets;
    };
    const block = blocksOf(sheet);
    const two = [...Map.groupBy(negatives, (n) => `${n.cell.at.col} ${block(n.cell.at.row)[0]} ${n.unit}`).values()].flatMap((all) => twoForms(now.model, all, isNew));
    const [one] = two;
    if (one === undefined) return [];
    const odd = two.flatMap((t) => t.odd);
    const many = odd.length > 1;
    const codes = [...new Set(two.map((t) => `\`${codeOf(now.model, t.other.cell)}\``))];
    return [{
      key: `minus ${sheet.name}`,
      at: cellsOn(sheet.name, odd.map((n) => n.cell.at)),
      seen: `${many ? "show negative figures" : "shows a negative figure"} as "${one.odd[0]?.shown ?? ""}", where the others of ${many ? "their columns" : "its column"} stand as "${one.other.shown}"`,
      fix: `Give ${many ? "them" : "it"} the number format of the others${codes.length === 1 ? `, ${listed(codes)}` : ""}`,
      rank: 2,
    }];
  });
}
