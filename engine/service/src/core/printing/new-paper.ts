// The paper a sheet that names none takes with its print set-up. A sheet of a book that prints already goes as the
// book's other sheets do. A new book's sheets go by the country its text tells of, by the rule a new Word file's page
// follows (starters/paper.ts): its language, else the sign of its amounts, else how its English is spelled.
import { languageName } from "@agentic-office/contracts/marks";
import type { SheetKey } from "@agentic-office/types";
import type { SheetModel, WorkbookModel } from "../sml/index.ts";
import { languageOfWords } from "../starters/language.ts";
import { otherScript, paperOfLanguage, spelling } from "../starters/paper.ts";

const [LETTER, A4] = [1, 9] as const;
/** Cells read for what tells the country: past so many, a book has told it. */
const CELLS = 5_000;
/** Signs of money of countries that print on A4. */
const FOREIGN = /[£€¥₹₺₽₩₪]|R\$/u;
/** A dollar sign a number format shows, "$"#,##0 or [$$-409], and not the mark of a currency or language, [$£-809]. */
const DOLLARS = /(?<![[R])\$/u;

export interface PaperChoice {
  readonly size: number;
  /** What tells the country: "its amounts are in £". */
  readonly why: string;
}

/** The texts of a book's cells, and the number formats of its other cells. */
function toldBy(model: WorkbookModel): { readonly text: string; readonly formats: string } {
  const texts = new Set<string>(model.sheets.map((s) => s.name));
  const formats = new Set<string>();
  let left = CELLS;
  for (const s of model.sheets)
    for (const r of s.cells.rowNumbers()) {
      const cells = s.cells.row(r).slice(0, left);
      left -= cells.length;
      for (const c of cells)
        if (c.input.kind === "text") texts.add(c.input.s);
        else formats.add(model.styles.classOf(c.xf)?.numberFormat.code ?? "");
    }
  return { text: [...texts].join("\n"), formats: [...formats].join("\n") };
}

/** The paper of the country a book's text tells of, and what tells it; null where nothing does. */
export function paperTold(model: WorkbookModel): PaperChoice | null {
  const { text, formats } = toldBy(model);
  if (otherScript(text)) return { size: A4, why: "its words are in another script than Latin" };
  const spoken = languageOfWords(text);
  const paper = spoken === null ? null : paperOfLanguage(spoken);
  if (spoken !== null && paper !== null) {
    const name = languageName(spoken);
    return { size: paper === "a4" ? A4 : LETTER, why: `its words are ${name}` };
  }
  const spelled = spelling(text);
  const foreign = FOREIGN.exec(`${formats}\n${text}`)?.[0];
  const dollars = DOLLARS.test(formats) || /\$\d/u.test(text);
  if (spelled === "American") return { size: LETTER, why: "its words are spelled the American way" };
  // Dollars beside British spelling are as much Canada's, which prints on Letter, as Australia's.
  if (dollars) return null;
  if (foreign !== undefined) return { size: A4, why: `its amounts are in ${foreign}` };
  return spelled === null ? null : { size: A4, why: "its words are spelled the British way" };
}

/** The paper most of the book's other sheets name; null where none names one. */
function paperBeside(model: WorkbookModel, sheet: SheetModel): number | null {
  const count = new Map<number, number>();
  for (const s of model.sheets)
    if (s.key !== sheet.key && s.paper.fixed)
      count.set(s.paper.size, (count.get(s.paper.size) ?? 0) + 1);
  return [...count].sort((a, b) => b[1] - a[1])[0]?.[0] ?? null;
}

/**
 * The paper a sheet prints on once its print set-up is written; null for none named, which Excel prints on the
 * printer's own. `fresh` tells the sheets the turn fills from nothing: where a sheet beside them printed before, and
 * names no paper, theirs name none either, so the book prints on one.
 */
export function newPaper(
  model: WorkbookModel,
  sheet: SheetModel,
  fresh: (sheet: SheetKey) => boolean = () => false,
): number | null {
  const own = sheet.print.page.paper ?? paperBeside(model, sheet);
  if (own !== null || model.sheets.some((s) => s.cells.count > 0 && !fresh(s.key))) return own;
  return paperTold(model)?.size ?? null;
}
