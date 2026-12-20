// A sheet's print set-up written (ECMA-376 Part 1): one page wide is <pageSetUpPr fitToPage="1"> in <sheetPr> with
// <pageSetup fitToWidth="1" fitToHeight="0">, landscape is the page set-up's orientation, and the rows printed atop
// every page and the columns at the left of every page are the sheet's _xlnm.Print_Titles name in the workbook part,
// scoped to the sheet by its place in <sheets>. Every other attribute and character of both parts is kept.
import type { OpenDocument } from "@agentic-office/contracts";
import { columnLetters, quoteSheet } from "@agentic-office/types";
import type { PartEdit } from "../opc/index.ts";
import { childNamed, childrenNamed, removal, tokensOf } from "../refs/sheet-xml.ts";
import { newPaper } from "../printing/index.ts";
import type { PrintFacts, SheetModel, WorkbookModel } from "../sml/index.ts";
import {
  attributesOf,
  elementRange,
  escapeAttribute,
  escapeText,
  spliceXml,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import { cellPrefix } from "./rows.ts";

/** CT_Worksheet's children after <pageSetup>: a new one goes before the first of them. */
const AFTER_SETUP = [
  "headerFooter",
  "rowBreaks",
  "colBreaks",
  "customProperties",
  "cellWatches",
  "ignoredErrors",
  "smartTags",
  "drawing",
  "legacyDrawing",
  "legacyDrawingHF",
  "drawingHF",
  "picture",
  "oleObjects",
  "controls",
  "webPublishItems",
  "tableParts",
  "extLst",
];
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

/** An attribute set on an element's start tag: its value replaced, or the attribute added after the name. */
function setAttr(t: XmlTokens, el: number, name: string, value: string): XmlSplice {
  const a = attributesOf(t, el).find((x) => x.name === name);
  const v = escapeAttribute(value, '"');
  if (a !== undefined) return { from: a.valueStart, to: a.valueEnd, text: v };
  const at = t.nameEnd[el] ?? 0;
  return { from: at, to: at, text: ` ${name}="${v}"` };
}

/** Where a new child goes: before the first of `after` the parent holds, else before its end tag. */
function slot(t: XmlTokens, parent: number, after: readonly string[]): number {
  const next = after.map((n) => childNamed(t, parent, n)).find((el) => el !== undefined);
  return next === undefined ? (t.start[t.pair[parent] ?? parent] ?? 0) : elementRange(t, next).from;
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

function setupSplices(t: XmlTokens, p: string, to: PrintFacts, paper: number | null): XmlSplice[] {
  const attrs: [string, string][] = [["orientation", to.landscape ? "landscape" : "portrait"]];
  if (to.fitWidth) attrs.push(["fitToWidth", "1"], ["fitToHeight", "0"]);
  const old = childNamed(t, t.root, "pageSetup");
  if (old !== undefined) return attrs.map(([n, v]) => setAttr(t, old, n, v));
  const margins = childNamed(t, t.root, "pageMargins");
  const at = margins === undefined ? slot(t, t.root, AFTER_SETUP) : elementRange(t, margins).to;
  const named: [string, string][] = paper === null ? [] : [["paperSize", String(paper)]];
  const all = [...named, ...attrs];
  const text = `<${p}pageSetup${all.map(([n, v]) => ` ${n}="${v}"`).join("")}/>`;
  return [{ from: at, to: at, text }];
}

/** The sheet's part with its fit and orientation as `to` says. */
function sheetEdit(doc: OpenDocument, model: WorkbookModel, ask: PrintAsk): PartEdit {
  if (ask.sheet.part === null) throw new RangeError(`sheet ${ask.sheet.name} has no part`);
  const t = tokensOf(doc, ask.sheet.part);
  const p = cellPrefix(t);
  const paper = newPaper(model, ask.sheet);
  const splices = [...fitSplices(t, p, ask.to.fitWidth), ...setupSplices(t, p, ask.to, paper)];
  return { part: ask.sheet.part, text: spliceXml(t.source, splices) };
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

function namesSplices(t: XmlTokens, p: string, asks: readonly PrintAsk[]): XmlSplice[] {
  const list = childNamed(t, t.root, "definedNames");
  const named = list === undefined ? [] : childrenNamed(t, list, "definedName");
  const out: XmlSplice[] = [];
  const added: string[] = [];
  for (const a of asks) {
    const el = named.find((n) => {
      const attrs = attributesOf(t, n);
      const name = attrs.find((x) => x.name === "name")?.raw.toLowerCase();
      return (
        name === "_xlnm.print_titles" &&
        attrs.find((x) => x.name === "localSheetId")?.raw === String(a.index)
      );
    });
    const text = titlesText(a.sheet.name, a.to);
    const item = `<${p}definedName name="_xlnm.Print_Titles" localSheetId="${a.index}">${escapeText(text)}</${p}definedName>`;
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

/**
 * Each asked sheet's part, and the workbook part when `titled`, the asks whose repeated rows or columns change, is not
 * empty.
 */
export function printEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  asks: readonly PrintAsk[],
  titled: readonly PrintAsk[],
): PartEdit[] {
  const sheets = asks.map((a) => sheetEdit(doc, model, a));
  if (titled.length === 0) return sheets;
  const t = tokensOf(doc, model.part);
  const p = cellPrefix(t);
  return [...sheets, { part: model.part, text: spliceXml(t.source, namesSplices(t, p, titled)) }];
}
