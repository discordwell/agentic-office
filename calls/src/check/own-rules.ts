// The cells that a rule by a formula of one's own does not allow, where the rule is new since the file as it was: Excel
// asks it as somebody types and says nothing of what stands there. The formula is worked out for each cell in one beside
// the sheet's last column, in a copy that nobody gets.
import { shownFormula, translateFormula } from "@agentic-office/service/core/formula";
import { isFilled, regionsOf, shownText } from "@agentic-office/service/core/regions";
import type { SheetModel, Validation, WorkbookModel } from "@agentic-office/service/core/sml";
import type { CellAt } from "@agentic-office/types";
import { addressOf, cellSaid } from "../book/address.ts";
import { changeBook } from "../book/change.ts";
import { bookReady } from "../book/open.ts";
import type { BookEdit } from "../book/types.ts";
import type { Note } from "../types.ts";
import type { Checked, Found } from "./types.ts";

/** So many cells are looked at, and so many named. */
const MOST = 500;
const NAMED = 3;

interface Asked {
  readonly sheet: SheetModel;
  readonly rule: Validation;
  readonly at: CellAt;
  readonly shown: string;
}

/** The filled cells under rules that the workbook did not have; no heading, which a rule on a whole column is not for. */
function askedOf(was: WorkbookModel, now: WorkbookModel): Asked[] {
  return now.sheets.flatMap((sheet) => {
    const old = was.sheets.find((s) => s.name === sheet.name);
    const rules = sheet.validations.filter((v) => v.type === "custom" && old?.validations.some((o) => o.type === "custom" && o.formula1 === v.formula1 && JSON.stringify(o.at) === JSON.stringify(v.at)) !== true);
    if (rules.length === 0) return [];
    const heads = regionsOf(sheet, now);
    const isHeading = (at: CellAt): boolean => heads.some((t) => t.headerRow === at.row && t.range.left <= at.col && at.col <= t.range.right);
    return sheet.cells.rowNumbers().flatMap((row) =>
      sheet.cells.row(row).flatMap((c): Asked[] => {
        const rule = rules.find((v) => v.at.some((a) => a.top <= row && row <= a.bottom && a.left <= c.at.col && c.at.col <= a.right));
        return rule === undefined || !isFilled(c) || isHeading(c.at) ? [] : [{ sheet, rule, at: c.at, shown: shownText(c, now).shown }];
      }),
    );
  });
}

export async function offOwnRules(file: Uint8Array, against: Uint8Array, limitMs: number): Promise<Pick<Checked, "found" | "notes">> {
  const [was, now] = [await bookReady(against), await bookReady(file)];
  if (!was.ok || !now.ok) return { found: [], notes: [] };
  const all = askedOf(was.book.model, now.book.model);
  const asked = all.slice(0, MOST);
  if (asked.length === 0) return { found: [], notes: [] };
  const beside = new Map<string, number>();
  const places = asked.map(({ sheet, at }) => {
    const key = `${sheet.name}!${at.row}`;
    const k = (beside.get(key) ?? 0) + 1;
    beside.set(key, k);
    return { sheet: sheet.name, cell: cellSaid(at.row, (sheet.used?.right ?? 0) + 2 + k) };
  });
  const edits = asked.map(({ rule, at }, k): BookEdit => {
    const [first] = rule.at;
    const own = first === undefined ? null : translateFormula(rule.formula1, { row: first.top, col: first.left }, at);
    const { sheet, cell } = places[k] ?? { sheet: "", cell: "" };
    return { cell: addressOf(sheet, cell), formula: `=${shownFormula(own?.text ?? rule.formula1)}` };
  });
  const r = await changeBook(file, edits, { author: "ao", limitMs });
  const held = new Map((r.ok ? r.changes : []).flatMap((c) => c.holds.map((h) => [`${h.sheet}!${h.cell}`, h.value] as const)));
  const answers = asked.map((a, k) => ({ ...a, value: held.get(`${places[k]?.sheet}!${places[k]?.cell}`) ?? null }));
  const unknown = answers.filter((a) => a.value === null).length + all.length - asked.length;
  const notes: Note[] = unknown === 0 ? [] : [{ code: "rule_not_worked_out", line: null, said: `Whether ${unknown === 1 ? "one cell keeps" : `${unknown} cells keep`} to a rule by a formula of its own was not worked out here.` }];
  const off = answers.filter(({ value }) => value === false || value === 0 || (typeof value === "object" && value !== null && "error" in value));
  const found = [...Map.groupBy(off, (a) => a.rule).values()].flatMap((cells): Found[] => {
    const [first] = cells;
    if (first === undefined) return [];
    const named = cells.slice(0, NAMED).map((c) => `${cellSaid(c.at.row, c.at.col)} "${c.shown}"`).join(", ");
    const more = cells.length > NAMED ? ` and ${cells.length - NAMED} more` : "";
    return [{ code: "off_its_rule", line: addressOf(first.sheet.name, cellSaid(first.at.row, first.at.col)), said: `Sheet "${first.sheet.name}": ${named}${more} ${cells.length === 1 ? "is" : "are"} not what the rule =${shownFormula(first.rule.formula1)} allows.` }];
  });
  return { found, notes };
}
