// The workbook part of a copy that prints only some sheets, for a drawing (ao look, a workbook drawn as PDF pages):
// the sheets that print visible and active, the others hidden, and no print area on a sheet that does not print,
// since LibreOffice draws a hidden sheet's print area where Excel prints nothing.
import type { OpenDocument } from "@agentic-office/contracts";
import { partXml, type PartEdit } from "../opc/index.ts";
import type { WorkbookModel } from "../sml/index.ts";
import {
  attributesOf,
  childElements,
  localName,
  spliceXml,
  tagName,
  type XmlSplice,
} from "../xml/index.ts";

/**
 * The workbook part with only the sheets at `printing` (places in <sheets>, from 0) visible, the first of them the
 * active tab, and `area` as the print area of the sheet at its index; with `printing` null, the sheets stay as the
 * file sets them. Either way no sheet that does not print keeps its print area. null when that is the part as it is.
 */
export function printingOnly(
  doc: OpenDocument,
  model: WorkbookModel,
  printing: readonly number[] | null,
  area: { readonly index: number; readonly text: string } | null,
): PartEdit | null {
  const read = partXml(doc, model.part);
  if (read === undefined || !read.ok) throw new Error(`${model.part} does not read`);
  const t = read.xml.tokens;
  const kids = (parent: number, local: string): number[] =>
    childElements(t, parent).filter((k) => localName(tagName(t, k)) === local);
  const attr = (el: number, name: string) => attributesOf(t, el).find((a) => a.name === name);
  const set = (el: number, name: string, value: string): XmlSplice => {
    const a = attr(el, name);
    if (a !== undefined) return { from: a.valueStart, to: a.valueEnd, text: value };
    const at = t.nameEnd[el] ?? 0;
    return { from: at, to: at, text: ` ${name}="${value}"` };
  };
  const splices: XmlSplice[] = [];
  const sheets = kids(t.root, "sheets")[0] ?? -1;
  const first = printing?.[0];
  if (printing !== null && first !== undefined) {
    kids(sheets, "sheet").forEach((el, k) => {
      if (printing.includes(k)) splices.push(set(el, "state", "visible"));
      else if (attr(el, "state")?.raw !== "veryHidden") splices.push(set(el, "state", "hidden"));
    });
    const views = kids(t.root, "bookViews")[0];
    for (const view of views === undefined ? [] : kids(views, "workbookView"))
      splices.push(set(view, "activeTab", String(first)), set(view, "firstSheet", String(first)));
    // With no view, the first sheet is the active one, which LibreOffice shows and draws though it is hidden.
    if (views === undefined) {
      const at = t.start[sheets] ?? 0;
      const view = `<bookViews><workbookView activeTab="${first}" firstSheet="${first}"/></bookViews>`;
      splices.push({ from: at, to: at, text: view });
    }
  }
  const names = kids(t.root, "definedNames")[0];
  const areas = (names === undefined ? [] : kids(names, "definedName")).filter(
    (el) => attr(el, "name")?.raw === "_xlnm.Print_Area",
  );
  const whole = (el: number) => ({
    from: t.start[el] ?? 0,
    to: t.start[(t.pair[el] ?? el) + 1] ?? 0,
  });
  const prints = (el: number): boolean => {
    const k = attr(el, "localSheetId")?.raw;
    if (k === undefined) return true;
    return printing === null
      ? model.sheets[Number(k)]?.state === "visible"
      : printing.includes(Number(k));
  };
  for (const el of areas.filter((a) => !prints(a))) splices.push({ ...whole(el), text: "" });
  if (area !== null) {
    const text = `<definedName name="_xlnm.Print_Area" localSheetId="${area.index}">${area.text}</definedName>`;
    const old = areas.find((el) => attr(el, "localSheetId")?.raw === String(area.index));
    const close = (el: number): number => t.start[t.pair[el] ?? el] ?? 0;
    const list = `<definedNames>${text}</definedNames>`;
    if (old !== undefined) splices.push({ ...whole(old), text });
    // openpyxl writes an empty <definedNames/> in a book with no names, which has no end tag to go before.
    else if (names !== undefined && t.pair[names] === names) splices.push({ ...whole(names), text: list });
    else if (names !== undefined) splices.push({ from: close(names), to: close(names), text });
    else {
      const after = t.start[(t.pair[sheets] ?? sheets) + 1] ?? 0;
      splices.push({ from: after, to: after, text: list });
    }
  }
  if (splices.length === 0) return null;
  return { part: model.part, text: spliceXml(t.source, splices) };
}
