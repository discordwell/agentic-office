// A workbook's charts as doc.render reads them: each titled chart, and for a column, line or area chart whose
// categories are text cells and whose series the file colours in no grey, those texts.
import type { OpenDocument } from "@agentic-office/contracts";
import { columnNumber } from "@agentic-office/types";
import { partXml } from "../../core/opc/index.ts";
import type { ChartModel } from "../../core/sml/chart-model.ts";
import type { SheetModel, WorkbookModel } from "../../core/sml/model.ts";
import { chromatic, type SheetChart } from "../../render/sheet-charts.ts";

const REF = /^(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/u;
/** Theme colours that draw in grey or in the page's own colours. */
const GREYS = /^(?:accent3|bg\d|tx\d|dk\d|lt\d)$/u;

/** The text of each cell a reference names, in order; null when one is not text. */
function texts(model: WorkbookModel, ref: string | null): string[] | null {
  const m = ref === null ? null : REF.exec(ref);
  if (m === null) return null;
  const name = (m[1] ?? m[2] ?? "").replaceAll("''", "'");
  const sheet: SheetModel | undefined = model.sheets.find((s) => s.name === name);
  if (sheet === undefined) return null;
  const [c0, r0] = [columnNumber(m[3] ?? ""), Number(m[4])];
  const [c1, r1] = [
    m[5] === undefined ? c0 : columnNumber(m[5]),
    m[6] === undefined ? r0 : Number(m[6]),
  ];
  const out: string[] = [];
  for (let r = r0; r <= r1; r++)
    for (let c = c0; c <= c1; c++) {
      const cell = sheet.cells.get(r, c);
      const v =
        cell?.cached ??
        (cell?.input.kind === "text" ? { kind: "text" as const, s: cell.input.s } : null);
      if (v?.kind !== "text") return null;
      out.push(v.s);
    }
  return out;
}

/** The file names a grey for one of its series. */
function greySeries(doc: OpenDocument, chart: ChartModel): boolean {
  const read = partXml(doc, chart.part);
  if (read === undefined || !read.ok) return true;
  const sers = read.xml.text.match(/<c:ser\b[\s\S]*?<\/c:ser>/gu) ?? [];
  return sers.some(
    (s) =>
      [...s.matchAll(/srgbClr val="([0-9A-Fa-f]{6})"/gu)].some(
        (m) => !chromatic(`#${m[1] ?? ""}`),
      ) || [...s.matchAll(/schemeClr val="(\w+)"/gu)].some((m) => GREYS.test(m[1] ?? "")),
  );
}

/** The category texts the empty-plot rule reads, or null where it does not apply. */
function categoriesOf(doc: OpenDocument, model: WorkbookModel, c: ChartModel): string[] | null {
  if (!(c.kind === "column" || c.kind === "line" || c.kind === "area")) return null;
  const categories = texts(model, c.series[0]?.categories ?? null);
  if (categories === null || categories.length === 0 || greySeries(doc, c)) return null;
  return categories;
}

export function sheetCharts(doc: OpenDocument, model: WorkbookModel): SheetChart[] {
  return model.sheets.flatMap((s) =>
    s.charts.flatMap((c): SheetChart[] =>
      c.title === null
        ? []
        : [{ sheet: s.name, title: c.title, categories: categoriesOf(doc, model, c) }],
    ),
  );
}
