// ao look on a workbook: its printed pages drawn as a Word file's are (look.ts), with each sheet's print estimate,
// pages across and down and the scale. --sheet draws one sheet and --range one cell range of it, on a copy where the
// other sheets are hidden and the range is the print area; --pages draws some pages; --zoom draws them larger, for
// small print.
import { readFileSync } from "node:fs";
import { printPagesText, type OpenDocument } from "@agentic-office/contracts";
import {
  attributesOf,
  childElements,
  escapeText,
  localName,
  partXml,
  replaceParts,
  savePackage,
  spliceXml,
  tagName,
  type XmlSplice,
} from "@agentic-office/service/core";
import { printPagesOf } from "@agentic-office/service/core/printing";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { formatA1, parseA1 } from "@agentic-office/types";
import { limitOf, type Limit } from "../limit.ts";
import { aoLook, type LookView } from "../look.ts";
import { pathsOf } from "@agentic-office/host/state";
import type { Said } from "../verbs.ts";
import { modelOf } from "./layout.ts";

export interface XlsxLookAsk {
  readonly sheet?: string | undefined;
  readonly range?: string | undefined;
  readonly pages?: string | undefined;
  readonly zoom?: string | undefined;
}

const said = (text: string): Said => ({ exit: 2, text: `ao look: ${text}` });
const FIRST_PAGES = 20;

/** "3", "3-5", "1,4,6-7" as page numbers; null when it reads as none. A deck's look reads its slides so too. */
export function pagesOf(text: string): number[] | null {
  const out: number[] = [];
  for (const part of text.split(",")) {
    const m = /^\s*(\d+)\s*(?:-\s*(\d+))?\s*$/u.exec(part);
    if (m === null) return null;
    const [a, z] = [Number(m[1]), Number(m[2] ?? m[1])];
    if (a < 1 || z < a || z - a > 500) return null;
    for (let p = a; p <= z; p++) out.push(p);
  }
  return out;
}

/** A copy of the workbook with only `sheet` printing, and `range` as its print area when given. */
function printingOnly(
  doc: OpenDocument,
  model: WorkbookModel,
  sheet: SheetModel,
  range: string | null,
): Uint8Array {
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
  const index = model.sheets.indexOf(sheet);
  const splices: XmlSplice[] = [];
  const sheets = kids(t.root, "sheets")[0] ?? -1;
  kids(sheets, "sheet").forEach((el, k) => {
    if (k === index) splices.push(set(el, "state", "visible"));
    else if (attr(el, "state")?.raw !== "veryHidden") splices.push(set(el, "state", "hidden"));
  });
  for (const view of kids(kids(t.root, "bookViews")[0] ?? -1, "workbookView"))
    splices.push(set(view, "activeTab", String(index)), set(view, "firstSheet", String(index)));
  if (range !== null) {
    const area = `<definedName name="_xlnm.Print_Area" localSheetId="${index}">${range}</definedName>`;
    const names = kids(t.root, "definedNames")[0];
    const old =
      names === undefined
        ? undefined
        : kids(names, "definedName").find(
            (el) =>
              attr(el, "name")?.raw === "_xlnm.Print_Area" &&
              attr(el, "localSheetId")?.raw === String(index),
          );
    const close = (el: number): number => t.start[t.pair[el] ?? el] ?? 0;
    if (old !== undefined)
      splices.push({
        from: t.start[old] ?? 0,
        to: t.start[(t.pair[old] ?? old) + 1] ?? 0,
        text: area,
      });
    else if (names !== undefined)
      splices.push({ from: close(names), to: close(names), text: area });
    else {
      const after = t.start[(t.pair[sheets] ?? sheets) + 1] ?? 0;
      splices.push({ from: after, to: after, text: `<definedNames>${area}</definedNames>` });
    }
  }
  const edited = replaceParts(doc, [{ part: model.part, text: spliceXml(t.source, splices) }]);
  if (!edited.ok) throw new Error(edited.refusal.detail);
  return savePackage(edited.doc);
}

/** Each printing sheet's estimate: "sheet "Items" prints about 2 pages wide and 5 tall at about 62% on Letter". */
const estimates = (model: WorkbookModel, only: SheetModel | null): string[] =>
  model.sheets
    .filter((s) => s.kind === "worksheet" && s.state === "visible" && s.cells.count > 0)
    .filter((s) => only === null || s === only)
    .map((s) => `sheet ${JSON.stringify(s.name)} ${printPagesText(printPagesOf(model, s))}`);

/** The sheet and the range asked, or why they name none. */
function placeOf(
  model: WorkbookModel,
  ask: XlsxLookAsk,
): { sheet: SheetModel | null; range: string | null } | string {
  const named = ask.range === undefined ? null : parseA1(ask.range);
  if (named?.ok === false) return `--range ${ask.range} is no cell range: write it as A1:H40`;
  const name = ask.sheet ?? named?.sheet ?? null;
  const sheet = name === null ? null : (model.sheets.find((s) => s.name === name) ?? null);
  if (name !== null && sheet === null)
    return `no sheet ${JSON.stringify(name)}: the sheets are ${model.sheets.map((s) => s.name).join(", ")}`;
  if (named !== null && sheet === null)
    return "--range needs its sheet: --sheet <name>, or the range as Sheet!A1:H40";
  return {
    sheet,
    range: named === null || sheet === null ? null : formatA1(named.range, sheet.name),
  };
}

/** A print area's text: its references absolute, Items!$A$1:$H$40, escaped for the workbook part. */
const printArea = (range: string): string =>
  escapeText(
    range.replace(
      /!(.*)$/u,
      (_, refs: string) => `!${refs.replace(/([A-Z]+)(\d+)/gu, "$$$1$$$2")}`,
    ),
  );

export async function xlsxLook(
  file: string,
  out: string | null,
  env: NodeJS.ProcessEnv,
  ask: XlsxLookAsk,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const p = pathsOf(file);
  const opened = modelOf(new Uint8Array(readFileSync(p.file)));
  if (typeof opened === "string") return said(`${p.name} cannot be opened: ${opened}`);
  const { doc, model } = opened;
  const place = placeOf(model, ask);
  if (typeof place === "string") return said(place);
  const { sheet, range } = place;
  // A long book's every page takes minutes to draw: unless asked, the first pages only.
  const pages = pagesOf(ask.pages ?? `1-${FIRST_PAGES}`);
  if (ask.pages !== undefined && pages === null)
    return said(`--pages ${ask.pages}: write pages as 3, 3-5 or 1,4`);
  const zoom = Number(ask.zoom ?? 1);
  if (!Number.isInteger(zoom) || zoom < 1 || zoom > 4) return said("--zoom takes 1, 2, 3 or 4");
  const alone = range ?? (sheet === null ? null : `sheet ${JSON.stringify(sheet.name)}`);
  const view: LookView = {
    bytes:
      sheet === null
        ? null
        : printingOnly(doc, model, sheet, range === null ? null : printArea(range)),
    pages,
    zoom,
    of: alone === null ? "" : ` (${alone} alone)`,
    after: estimates(model, sheet),
  };
  return aoLook(file, out, env, view, limit);
}
