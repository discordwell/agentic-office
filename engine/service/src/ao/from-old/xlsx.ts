// What stands in the .xlsx made from an old workbook, read from the file as every save reads one.
import type { OpenDocument } from "@agentic-office/contracts";
import { graphOf } from "../../core/calc/index.ts";
import { packageParts, partXml } from "../../core/opc/index.ts";
import { readWorkbook, type SheetModel, type WorkbookModel } from "../../core/sml/index.ts";
import { isOwnName, place, type BookCell, type BookStands } from "./book-types.ts";
import { walkXml } from "./walk.ts";
import { wordsIn } from "./words.ts";

/** A sheet's values; every cell an array's formula fills is worked out by it, though it stands in the first alone. */
function cellsOf(sheet: SheetModel): Map<string, BookCell> {
  const out = new Map<string, BookCell>();
  const fills = new Map<string, string>();
  for (const row of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(row)) {
      const { input } = c;
      const formula = input.kind === "formula" ? input.text : null;
      const spill = c.formula?.spill ?? null;
      if (spill !== null && formula !== null)
        for (let r = spill.top; r <= spill.bottom; r++) for (let k = spill.left; k <= spill.right; k++) fills.set(place(r, k), formula);
      const value = c.cached ?? (input.kind === "empty" || input.kind === "formula" ? null : input);
      if (value !== null && !(value.kind === "text" && value.s === ""))
        out.set(place(c.at.row, c.at.col), { value, formula: formula ?? fills.get(place(c.at.row, c.at.col)) ?? null });
    }
  return out;
}

/** The formulas that read the clock or draw a number by chance, themselves or through the cells they read. */
function clockCells(model: WorkbookModel): ReadonlyMap<SheetModel["key"], ReadonlySet<string>> {
  const own = model.sheets.flatMap((s) => [...s.cells.rowNumbers()].flatMap((r) => [...s.cells.row(r)].filter((c) => c.formula?.volatile === "environment")));
  const all = own.length === 0 ? [] : graphOf(model).closure(own.map((c) => c.at));
  return new Map(model.sheets.map((s) => [s.key, new Set(all.filter((at) => at.sheet === s.key).map((at) => place(at.row, at.col)))]));
}

/** The pictures, charts and words of the drawings that lie over the sheets. */
function drawingsOf(doc: OpenDocument): { readonly pictures: number; readonly charts: number; readonly linked: number; readonly boxes: string[] } {
  let [pictures, charts, linked, shown] = [0, 0, 0, false];
  const words: string[] = [];
  for (const part of packageParts(doc)) {
    if (!/drawing\+xml$/u.test(part.contentType ?? "") || /vml/iu.test(part.name)) continue;
    const read = partXml(doc, part.name);
    if (read?.ok !== true) continue;
    walkXml(read.xml.text, {
      open(name, attr) {
        if (name.startsWith("mc:") && name !== "mc:AlternateContent" && name !== "mc:Choice") return false;
        if (name === "xdr:pic") pictures++;
        if (name === "c:chart") charts++;
        if (name === "a:blip" && attr("r:link") !== undefined && attr("r:embed") === undefined) linked++;
        if (name === "a:t") shown = true;
        if (name === "a:p" || name === "a:br") words.push(" ");
        return true;
      },
      close(name) {
        if (name === "a:t") shown = false;
      },
      text(s) {
        if (shown) words.push(s);
      },
    });
  }
  return { pictures, charts, linked, boxes: wordsIn(words.join("")) };
}

export function xlsxStands(doc: OpenDocument): BookStands | null {
  const read = readWorkbook(doc);
  if (!read.ok) return null;
  const { model } = read;
  const clock = clockCells(model);
  return {
    sheets: model.sheets.map((s) => ({
      name: s.name,
      hidden: s.state !== "visible",
      cells: cellsOf(s),
      notes: new Map(s.notes.map((n) => [place(n.at.row, n.at.col), n.text])),
      clock: clock.get(s.key) ?? new Set(),
    })),
    from1904: model.date1904,
    ...drawingsOf(doc),
    names: model.names.filter((n) => n.builtin === null && !n.hidden && !isOwnName(n.name)).map((n) => n.name.toLowerCase()),
    others: packageParts(doc).filter((p) => /externalLink\+xml$/u.test(p.contentType ?? "")).length,
    macros: false,
  };
}
