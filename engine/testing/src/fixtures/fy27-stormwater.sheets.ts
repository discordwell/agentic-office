// The two worksheets of the FY27 stormwater fixture, written as Excel writes them: shared strings, shared formulas down
// E and F, cached values, a frozen header, a merge, a highlight, a list validation and a note.
import { LINES } from "./fy27-stormwater.lines.ts";

/** cellXfs indexes; fy27-stormwater.parts.ts writes them in this order. */
export const XF = {
  normal: 0,
  text: 1,
  header: 2,
  moneyInput: 3,
  money: 4,
  percent: 5,
  total: 6,
  rateInput: 7,
  percentInput: 8,
} as const;

export const FUNDS = [
  ["General", 0.4],
  ["Water", 0.25],
  ["Sewer", 0.2],
  ["Storm", 0.15],
] as const;

/** Shared strings in first use, so every text cell names its index. */
export class Strings {
  readonly #index = new Map<string, number>();
  readonly list: string[] = [];
  /** Text cells written, which sst count holds. */
  uses = 0;
  of(text: string): number {
    this.uses++;
    const at = this.#index.get(text);
    if (at !== undefined) return at;
    this.#index.set(text, this.list.length);
    this.list.push(text);
    return this.list.length - 1;
  }
}

export const esc = (s: string): string =>
  s
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;");
const text = (sst: Strings, at: string, s: string, xf: number): string =>
  `<c r="${at}" s="${xf}" t="s"><v>${sst.of(s)}</v></c>`;
const num = (at: string, n: number, xf: number): string => `<c r="${at}" s="${xf}"><v>${n}</v></c>`;
const formula = (at: string, f: string, v: number | string, xf: number): string =>
  typeof v === "string"
    ? `<c r="${at}" s="${xf}" t="str"><f>${esc(f)}</f><v>${esc(v)}</v></c>`
    : `<c r="${at}" s="${xf}"><f>${esc(f)}</f><v>${v}</v></c>`;
const row = (r: number, cells: readonly string[]): string =>
  `<row r="${r}">${cells.join("")}</row>`;

export const MAIN_NS =
  'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const MARGINS =
  '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>';

/** The shared formula of a column: the master writes it with its range, each follower names its group. */
function shared(
  at: string,
  f: string,
  v: number | string,
  xf: number,
  si: number,
  ref: string | null,
): string {
  const t = typeof v === "string" ? ' t="str"' : "";
  const body =
    ref === null
      ? `<f t="shared" si="${si}"/>`
      : `<f t="shared" ref="${ref}" si="${si}">${esc(f)}</f>`;
  return `<c r="${at}" s="${xf}"${t}>${body}<v>${typeof v === "string" ? esc(v) : v}</v></c>`;
}

/** F's groups: F87 holds the typed 0.042, so F5:F86 and F88:F211 are two groups. */
function changeCells(r: number, c: number, e: number): string {
  if (r === 87) return num("F87", 0.042, XF.percent);
  const [si, first, last] = r < 87 ? [1, 5, 86] : [2, 88, 211];
  const ref = r === first ? `F${first}:F${last}` : null;
  return shared(`F${r}`, `IF(C${r}=0,"",E${r}/C${r})`, c === 0 ? "" : e / c, XF.percent, si, ref);
}

export interface Totals {
  readonly c: number;
  readonly d: number;
}

export function linesSheet(sst: Strings): { readonly xml: string; readonly totals: Totals } {
  const rows: string[] = [
    row(1, [text(sst, "A1", "FY27 stormwater budget, line items", XF.header)]),
    row(2, [
      text(sst, "A2", "Draft for council, 14 October 2026", XF.text),
      text(sst, "G2", "Lines", XF.text),
      formula("H2", "COUNTA(B5:B211)", LINES.length, XF.text),
    ]),
    row(
      4,
      ["Fund", "Line", "FY26 actual", "FY27 request", "Change", "Change %"].map((h, i) =>
        text(sst, `${"ABCDEF"[i] ?? ""}4`, h, XF.header),
      ),
    ),
  ];
  let c = 0;
  let d = 0;
  for (const [r, fund, line, fy26, fy27] of LINES) {
    c += fy26;
    d += fy27 ?? 0;
    const e = (fy27 ?? 0) - fy26;
    rows.push(
      row(r, [
        text(sst, `A${r}`, fund, XF.text),
        text(sst, `B${r}`, line, XF.text),
        num(`C${r}`, fy26, XF.moneyInput),
        fy27 === null ? `<c r="D${r}" s="${XF.moneyInput}"/>` : num(`D${r}`, fy27, XF.moneyInput),
        shared(`E${r}`, `D${r}-C${r}`, e, XF.money, 0, r === 5 ? "E5:E211" : null),
        changeCells(r, fy26, e),
      ]),
    );
  }
  rows.push(
    row(212, [
      text(sst, "A212", "Total", XF.total),
      formula("C212", "SUM(C5:C211)", c, XF.total),
      formula("D212", "SUM(D5:D211)", d, XF.total),
      formula("E212", "D212-C212", d - c, XF.total),
      formula("F212", "E212/C212", (d - c) / c, XF.percent),
    ]),
  );
  const xml = [
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet ${MAIN_NS}>`,
    '<dimension ref="A1:H212"/>',
    '<sheetViews><sheetView tabSelected="1" workbookViewId="0"><pane ySplit="4" topLeftCell="A5" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A5" sqref="A5"/></sheetView></sheetViews>',
    '<sheetFormatPr defaultRowHeight="15"/>',
    '<cols><col min="1" max="1" width="10" customWidth="1"/><col min="2" max="2" width="34" customWidth="1"/><col min="3" max="6" width="15" customWidth="1"/></cols>',
    `<sheetData>${rows.join("")}</sheetData>`,
    '<mergeCells count="1"><mergeCell ref="A1:F1"/></mergeCells>',
    '<conditionalFormatting sqref="F5:F211"><cfRule type="expression" dxfId="0" priority="1"><formula>F5&gt;0.1</formula></cfRule></conditionalFormatting>',
    '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="A5:A211"><formula1>FundList</formula1></dataValidation></dataValidations>',
    MARGINS,
    '<legacyDrawing r:id="rId1"/>',
    "</worksheet>",
  ].join("");
  return { xml, totals: { c, d } };
}

export function ratesSheet(sst: Strings): string {
  const rows = [
    row(1, [text(sst, "A1", "Rates and assumptions", XF.header)]),
    row(4, [
      text(sst, "A4", "Base fee per month", XF.text),
      num("C4", 6.5, XF.rateInput),
      `<c r="D4" s="${XF.rateInput}"/>`,
    ]),
    row(5, [text(sst, "A5", "Growth assumption", XF.text), num("C5", 0.03, XF.percentInput)]),
    row(6, [text(sst, "A6", "Fund", XF.header), text(sst, "B6", "Share", XF.header)]),
    ...FUNDS.map(([fund, share], i) =>
      row(7 + i, [text(sst, `A${7 + i}`, fund, XF.text), num(`B${7 + i}`, share, XF.percentInput)]),
    ),
    row(11, [
      text(sst, "A11", "Total", XF.total),
      formula("B11", "SUM(B7:B10)", 1, XF.percentInput),
    ]),
    row(12, [text(sst, "A12", "Source: Finance memo 26-118", XF.text)]),
  ];
  return [
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet ${MAIN_NS}>`,
    '<dimension ref="A1:D12"/>',
    '<sheetViews><sheetView workbookViewId="0"/></sheetViews>',
    '<sheetFormatPr defaultRowHeight="15"/>',
    `<sheetData>${rows.join("")}</sheetData>`,
    MARGINS,
    '<drawing r:id="rId1"/>',
    "</worksheet>",
  ].join("");
}
