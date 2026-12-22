// A sheet's print set-up written (ECMA-376 Part 1): fitted to pages is <pageSetUpPr fitToPage="1"> in <sheetPr>, how
// many and every other setting of its pages are in page-settings.ts, and the rows printed atop every page, the columns
// at the left of every page and the cells that print are the sheet's _xlnm.Print_Titles and _xlnm.Print_Area names in
// the workbook part, scoped to the sheet by its place in <sheets>. Every other attribute and character is kept.
import type { OpenDocument } from "@agentic-office/contracts";
import { columnLetters, quoteSheet } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import { childNamed, childrenNamed, removal, tokensOf } from "../refs/sheet-xml.ts";
import { fitsPages, type PrintFacts, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import {
  attributesOf,
  elementRange,
  escapeText,
  spliceXml,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import { pageSplices, setAttr, slot } from "./page-settings.ts";
import { cellPrefix } from "./rows.ts";

/** CT_Workbook's children after <definedNames>. */
const AFTER_NAMES = [
  "calcPr",
  "oleSize",
  "customWorkbookViews",
  "pivotCaches",
  "smartTagPr",
  "smartTagTypes",
  "webPublishing",
  "fileRecoveryPr",
  "webPublishObjects",
  "extLst",
];

export interface PrintAsk {
  readonly sheet: SheetModel;
  /** Its place in <sheets>, from 0, which a local name's localSheetId counts. */
  readonly index: number;
  readonly to: PrintFacts;
}

function fitSplices(t: XmlTokens, p: string, fit: boolean): XmlSplice[] {
  const pr = childNamed(t, t.root, "sheetPr");
  const setup = `<${p}pageSetUpPr fitToPage="${fit ? 1 : 0}"/>`;
  if (pr === undefined) {
    if (!fit) return [];
    const at = t.start[t.root + 1] ?? 0;
    return [{ from: at, to: at, text: `<${p}sheetPr>${setup}</${p}sheetPr>` }];
  }
  const old = childNamed(t, pr, "pageSetUpPr");
  if (old !== undefined) return [setAttr(t, old, "fitToPage", fit ? "1" : "0")];
  if (!fit) return [];
  if (t.kind[pr] === TOKEN.empty) {
    const r = elementRange(t, pr);
    const open = t.source.slice(r.from, r.to).replace(/\s*\/>$/u, ">");
    return [{ ...r, text: `${open}${setup}</${p}sheetPr>` }];
  }
  const end = t.start[t.pair[pr] ?? pr] ?? 0;
  return [{ from: end, to: end, text: setup }];
}

/** The sheet's part with its fit, orientation and page settings as `to` says; what they leave as it was is not written. */
function sheetEdit(doc: OpenDocument, ask: PrintAsk): PartEdit {
  if (ask.sheet.part === null) throw new RangeError(`sheet ${ask.sheet.name} has no part`);
  const t = tokensOf(doc, ask.sheet.part);
  const p = cellPrefix(t);
  const was = ask.sheet.print;
  const fit = fitsPages(was) === fitsPages(ask.to) ? [] : fitSplices(t, p, fitsPages(ask.to));
  return { part: ask.sheet.part, text: spliceXml(t.source, [...fit, ...pageSplices(t, p, was, ask.to)]) };
}

/** The Print_Titles text of a sheet, its columns part then its rows part, as Excel writes them; "" for neither. */
function titlesText(name: string, to: PrintFacts): string {
  const { titleCols: c, titleRows: r } = to;
  return [
    ...(c === null
      ? []
      : [`${quoteSheet(name)}!$${columnLetters(c.first)}:$${columnLetters(c.last)}`]),
    ...(r === null ? [] : [`${quoteSheet(name)}!$${r.first}:$${r.last}`]),
  ].join(",");
}

/** The Print_Area text of a sheet: "A1:F40, H1:K9" with the sheet and its $ signs; a formula as it is; "" for none. */
function areaText(name: string, { page }: PrintFacts): string {
  if (page.area === null) return "";
  if (page.area.startsWith("=")) return page.area.slice(1);
  return page.area
    .split(",")
    .map((r) => `${quoteSheet(name)}!${r.trim().replace(/[A-Z]+|\d+/gu, "$$$&")}`)
    .join(",");
}

const NAMES = [
  ["_xlnm.Print_Area", areaText],
  ["_xlnm.Print_Titles", titlesText],
] as const;

function namesSplices(t: XmlTokens, p: string, asks: readonly PrintAsk[]): XmlSplice[] {
  const list = childNamed(t, t.root, "definedNames");
  const named = list === undefined ? [] : childrenNamed(t, list, "definedName");
  const out: XmlSplice[] = [];
  const added: string[] = [];
  for (const a of asks)
    for (const [builtin, textOf] of NAMES) {
      const text = textOf(a.sheet.name, a.to);
      if (text === textOf(a.sheet.name, a.sheet.print)) continue;
      const el = named.find((n) => {
        const attrs = attributesOf(t, n);
        const name = attrs.find((x) => x.name === "name")?.raw.toLowerCase();
        return (
          name === builtin.toLowerCase() &&
          attrs.find((x) => x.name === "localSheetId")?.raw === String(a.index)
        );
      });
      const item = `<${p}definedName name="${builtin}" localSheetId="${a.index}">${escapeText(text)}</${p}definedName>`;
      if (el !== undefined)
        out.push(text === "" ? removal(t, el) : { ...elementRange(t, el), text: item });
      else if (text !== "") added.push(item);
    }
  if (added.length === 0) return out;
  if (list === undefined) {
    const at = slot(t, t.root, AFTER_NAMES);
    return [
      ...out,
      { from: at, to: at, text: `<${p}definedNames>${added.join("")}</${p}definedNames>` },
    ];
  }
  const end = t.start[t.pair[list] ?? list] ?? 0;
  return [...out, { from: end, to: end, text: added.join("") }];
}

/** Each asked sheet's part, and the workbook part where a sheet's repeated rows or columns or its print area change. */
export function printEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  asks: readonly PrintAsk[],
): PartEdit[] {
  const sheets = asks.map((a) => sheetEdit(doc, a));
  const t = tokensOf(doc, model.part);
  const names = namesSplices(t, cellPrefix(t), asks);
  return names.length === 0 ? sheets : [...sheets, { part: model.part, text: spliceXml(t.source, names) }];
}
