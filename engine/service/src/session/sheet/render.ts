// How doc.render reads a workbook's printed pages: its sheets in tab order, each with whether it prints, its text
// cells' values, each cell's printed words and its cells' common font size, read against the drawn pages
// (render/sheet.ts). `anchors` names sheets.
import type { OpenDocument, RefusalReason } from "@agentic-office/contracts";
import { readSheetPages, type SheetLayout, type SheetText } from "../../render/sheet.ts";
import { numberKeys, wordKey, type PrintedCell } from "../../render/sheet-print.ts";
import { touchingColumns } from "../../core/regions/touching.ts";
import type { CellModel, CellValue, SheetModel, WorkbookModel } from "../../core/sml/model.ts";
import type { FormatLook } from "../render.ts";
import { sheetCharts } from "./charts.ts";
import type { SheetParts } from "./types.ts";

/** The value a cell shows: its cached result, or what was typed. */
function shown(c: CellModel): CellValue | null {
  if (c.cached !== null) return c.cached;
  return c.input.kind === "text" || c.input.kind === "number" ? c.input : null;
}

function sheetText(model: WorkbookModel, s: SheetModel): SheetText {
  const texts: string[] = [];
  const cells: PrintedCell[] = [];
  const sizes = new Map<number, number>();
  for (const row of s.cells.rowNumbers())
    for (const c of s.cells.row(row)) {
      const v = shown(c);
      if (v?.kind === "text" && v.s.trim() !== "") texts.push(v.s);
      const keys =
        v?.kind === "text"
          ? v.s
              .split(/\s+/u)
              .filter((w) => w !== "")
              .map(wordKey)
          : v?.kind === "number"
            ? numberKeys(v.n)
            : [];
      if (keys.length === 0) continue;
      cells.push({ row: c.at.row, col: c.at.col, keys });
      const size = model.styles.classOf(c.xf)?.font.size ?? 0;
      sizes.set(size, (sizes.get(size) ?? 0) + 1);
    }
  const prints =
    s.state === "visible" &&
    (s.kind === "chartsheet" || (s.kind === "worksheet" && s.cells.count > 0));
  const fontSize = [...sizes].sort((a, b) => b[1] - a[1])[0]?.[0] ?? 0;
  const touching = touchingColumns(model, s);
  return { name: s.name, prints, texts, fontSize, fitWidth: s.print.fitWidth, cells, touching };
}

function sheetLayout(doc: OpenDocument, model: WorkbookModel): SheetLayout {
  return { charts: sheetCharts(doc, model), sheets: model.sheets.map((s) => sheetText(model, s)) };
}

function sheetNamed(
  model: WorkbookModel,
  text: string,
):
  | { readonly ok: true; readonly anchor: string }
  | { readonly ok: false; readonly reason: RefusalReason } {
  if (model.sheets.some((s) => s.name === text)) return { ok: true, anchor: text };
  const names = model.sheets.map((s) => s.name).join(", ");
  return {
    ok: false,
    reason: {
      code: "invalid_input",
      issues: [
        {
          path: "anchors",
          problem: `no sheet named ${JSON.stringify(text)}`,
          expected: `a sheet's name: ${names}`,
          didYouMean: null,
        },
      ],
    },
  };
}

export const SHEET_LOOK: FormatLook<SheetParts> = {
  unit: "page",
  anchor: (doc, text) => sheetNamed(doc.state.model, text),
  read: (doc, pages) => readSheetPages(pages, sheetLayout(doc.state.doc, doc.state.model)),
};
