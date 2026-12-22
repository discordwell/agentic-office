// The workbook part for sheet operations: <sheets>, and every localSheetId, activeTab and firstSheet that counts
// sheets by position. A new worksheet gets its part, its relationship and its content type through registryEdits,
// and app.xml is retitled.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName, SheetKey } from "@agentic-office/types";
import {
  freeName,
  partXml,
  registryEdits,
  RelationshipIds,
  XML_DECLARATION,
  type PartEdit,
} from "../opc/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import {
  attributesOf,
  childElements,
  escapeAttribute,
  localName,
  spliceXml,
  tagName,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import { bookMarks } from "./marks.ts";
import { retitledApp } from "./titles.ts";

const ML = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WORKSHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

const child = (t: XmlTokens, i: number, local: string): number | undefined =>
  childElements(t, i).find((k) => localName(tagName(t, k)) === local);
const kids = (t: XmlTokens, i: number | undefined, local: string): number[] =>
  i === undefined ? [] : childElements(t, i).filter((k) => localName(tagName(t, k)) === local);

function attrSplice(
  t: XmlTokens,
  el: number,
  name: string,
  value: string | null,
): XmlSplice | null {
  const a = attributesOf(t, el).find((x) => x.name === name);
  if (a !== undefined && value !== null)
    return { from: a.valueStart, to: a.valueEnd, text: escapeAttribute(value, '"') };
  if (a !== undefined) {
    const start = t.start[el] ?? 0;
    let from = start + t.source.slice(start, a.valueStart).lastIndexOf(name);
    while (/\s/u.test(t.source[from - 1] ?? "")) from--;
    return { from, to: a.valueEnd + 1, text: "" };
  }
  if (value === null) return null;
  const end = (t.start[el + 1] ?? 0) - (t.kind[el] === TOKEN.empty ? 2 : 1);
  return { from: end, to: end, text: ` ${name}="${escapeAttribute(value, '"')}"` };
}

/** The worksheets' names in tab order, as app.xml titles them. */
export function worksheetNames(model: WorkbookModel): string[] {
  return model.sheets.filter((s) => s.kind === "worksheet").map((s) => s.name);
}

/** Splices that move every position-counting attribute: `to` maps an old position to its new one. */
export function positionSplices(t: XmlTokens, to: (at: number) => number): XmlSplice[] {
  const out: XmlSplice[] = [];
  for (const n of kids(t, child(t, t.root, "definedNames"), "definedName")) {
    const local = attributesOf(t, n).find((a) => a.name === "localSheetId");
    if (local === undefined) continue;
    const next = String(to(Number(local.raw)));
    if (next !== local.raw) out.push({ from: local.valueStart, to: local.valueEnd, text: next });
  }
  for (const v of kids(t, child(t, t.root, "bookViews"), "workbookView"))
    for (const key of ["activeTab", "firstSheet"]) {
      // An absent activeTab is the first sheet, which it follows; an absent firstSheet keeps the tab bar's start.
      const raw = attributesOf(t, v).find((a) => a.name === key)?.raw;
      const was = raw ?? (key === "activeTab" ? "0" : undefined);
      if (was === undefined) continue;
      const next = String(to(Number(was)));
      const s = next === was ? null : attrSplice(t, v, key, next);
      if (s !== null) out.push(s);
    }
  return out;
}

/**
 * A new <sheet>'s relationship id under the prefix the other sheets' have. A part that binds the prefix on each <sheet>
 * alone, as openpyxl writes it, gets the binding on the new one too.
 */
function relId(t: XmlTokens, sheets: number, id: string): string {
  const other = kids(t, sheets, "sheet").flatMap((s) => attributesOf(t, s));
  const p = other.find((a) => a.name.endsWith(":id"))?.name.slice(0, -3) ?? "r";
  const bound = [t.root, sheets].some((n) => attributesOf(t, n).some((a) => a.name === `xmlns:${p}`));
  return `${bound ? "" : `xmlns:${p}="${R}" `}${p}:id="${id}"`;
}

export interface SheetAdded {
  readonly key: SheetKey;
  readonly part: PartName;
  readonly edits: readonly PartEdit[];
}

/**
 * A new empty worksheet named `name`, after the sheet `after`, or first when it is null, with the print header and
 * footer the book's sheets carry alike (marks.ts).
 */
export function addSheetEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  name: string,
  after: SheetKey | null,
): SheetAdded {
  const read = partXml(doc, model.part);
  if (read === undefined || !read.ok) throw new RangeError("the workbook part does not read");
  const t = read.xml.tokens;
  const sheets = child(t, t.root, "sheets");
  if (sheets === undefined) throw new RangeError("the workbook part has no <sheets>");
  const list = kids(t, sheets, "sheet");
  const position = after === null ? 0 : model.sheets.findIndex((s) => s.key === after) + 1;
  const key = (Math.max(0, ...model.sheets.map((s) => s.key)) + 1) as SheetKey;
  const part = freeName(doc, "/xl/worksheets/", "sheet", true);
  const id = new RelationshipIds(doc).next(model.part);
  const reg = registryEdits(doc, [
    {
      source: model.part,
      fresh: [{ name: part, rel: `${R}/worksheet`, type: WORKSHEET_TYPE, id }],
    },
  ]);
  const tag = tagName(t, sheets);
  const p = tag.slice(0, tag.length - "sheets".length);
  const el = `<${p}sheet name="${escapeAttribute(name, '"')}" sheetId="${key}" ${relId(t, sheets, id)}/>`;
  const anchor = list[position];
  const at =
    anchor === undefined ? (t.start[t.pair[sheets] ?? sheets] ?? 0) : (t.start[anchor] ?? 0);
  const splices: XmlSplice[] = [
    { from: at, to: at, text: el },
    ...positionSplices(t, (k) => (k >= position ? k + 1 : k)),
  ];
  const body =
    `<worksheet xmlns="${ML}" xmlns:r="${R}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/>` +
    `</sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" ` +
    `top="0.75" bottom="0.75" header="0.3" footer="0.3"/>${bookMarks(doc, model) ?? ""}</worksheet>`;
  const tabs = (from: number, to?: number): string[] =>
    worksheetNames({ ...model, sheets: model.sheets.slice(from, to) });
  const app = retitledApp(doc, worksheetNames(model), [
    ...tabs(0, position),
    name,
    ...tabs(position),
  ]);
  const edits: PartEdit[] = [
    { part: model.part, text: spliceXml(t.source, splices) },
    { part, text: `${XML_DECLARATION}${body}` },
    ...reg.edits,
    ...(app === null ? [] : [app]),
  ];
  return { key, part, edits };
}

/** The tab a hidden active sheet hands on to: the next visible sheet, else the one before. */
function nextVisible(model: WorkbookModel, at: number, hidden: SheetKey): number {
  const ok = (i: number): boolean => {
    const s = model.sheets[i];
    return s !== undefined && s.key !== hidden && s.state === "visible";
  };
  for (let i = at + 1; i < model.sheets.length; i++) if (ok(i)) return i;
  for (let i = at - 1; i >= 0; i--) if (ok(i)) return i;
  return at;
}

/** tabSelected set or cleared on the first sheet view of a sheet's part. */
function selectedEdit(doc: OpenDocument, part: PartName | null, on: boolean): PartEdit | null {
  const read = part === null ? undefined : partXml(doc, part);
  if (part === null || read === undefined || !read.ok) return null;
  const t = read.xml.tokens;
  const view = kids(t, child(t, t.root, "sheetViews"), "sheetView")[0];
  if (view === undefined) return null;
  const s = attrSplice(t, view, "tabSelected", on ? "1" : null);
  const text = s === null ? t.source : spliceXml(t.source, [s]);
  return text === t.source ? null : { part, text };
}

/** The workbook made to open on a sheet: activeTab names it, and of the sheets' first views its own alone is selected. */
export function openedEdits(doc: OpenDocument, model: WorkbookModel, sheet: SheetKey): PartEdit[] {
  const read = partXml(doc, model.part);
  if (read === undefined || !read.ok) throw new RangeError("the workbook part does not read");
  const t = read.xml.tokens;
  const at = model.sheets.findIndex((s) => s.key === sheet);
  const sheets = child(t, t.root, "sheets");
  if (at < 0 || sheets === undefined) throw new RangeError(`no <sheet> for sheet ${String(sheet)}`);
  const view = kids(t, child(t, t.root, "bookViews"), "workbookView")[0];
  const splices: XmlSplice[] = [];
  if (view === undefined) {
    const from = t.start[sheets] ?? 0;
    const p = tagName(t, sheets).slice(0, -"sheets".length);
    const views = `<${p}bookViews><${p}workbookView activeTab="${at}"/></${p}bookViews>`;
    splices.push({ from, to: from, text: views });
  } else {
    const first = Number(attributesOf(t, view).find((a) => a.name === "firstSheet")?.raw ?? 0);
    // A tab bar that starts past the sheet would leave its tab out of sight.
    const shown = first > at ? attrSplice(t, view, "firstSheet", null) : null;
    splices.push(...[attrSplice(t, view, "activeTab", String(at)), shown].filter((s) => s !== null));
  }
  const tabs = model.sheets.flatMap((s) => selectedEdit(doc, s.part, s.key === sheet) ?? []);
  return [{ part: model.part, text: spliceXml(t.source, splices) }, ...tabs];
}

/**
 * A sheet's state set on its <sheet>. Hiding the active tab hands it to the next visible sheet, as Excel does, and
 * moves tabSelected with it.
 */
export function visibilityEdits(
  doc: OpenDocument,
  model: WorkbookModel,
  sheet: SheetKey,
  state: "visible" | "hidden",
): PartEdit[] {
  const read = partXml(doc, model.part);
  if (read === undefined || !read.ok) throw new RangeError("the workbook part does not read");
  const t = read.xml.tokens;
  const position = model.sheets.findIndex((s) => s.key === sheet);
  const el = kids(t, child(t, t.root, "sheets"), "sheet")[position];
  if (el === undefined) throw new RangeError(`no <sheet> at position ${position}`);
  const splices: XmlSplice[] = [];
  const s = attrSplice(t, el, "state", state === "visible" ? null : state);
  if (s !== null) splices.push(s);
  const out: PartEdit[] = [];
  const view = kids(t, child(t, t.root, "bookViews"), "workbookView")[0];
  const active = Number(
    view === undefined
      ? 0
      : (attributesOf(t, view).find((a) => a.name === "activeTab")?.raw ?? "0"),
  );
  if (state === "hidden" && active === position && view !== undefined) {
    const next = nextVisible(model, position, sheet);
    const a = attrSplice(t, view, "activeTab", String(next));
    if (a !== null) splices.push(a);
    const off = selectedEdit(doc, model.sheets[position]?.part ?? null, false);
    const on = selectedEdit(doc, model.sheets[next]?.part ?? null, true);
    if (off !== null) out.push(off);
    if (on !== null) out.push(on);
  }
  out.unshift({ part: model.part, text: spliceXml(t.source, splices) });
  return out;
}
