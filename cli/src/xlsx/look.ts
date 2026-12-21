// ao look on a workbook: its printed pages drawn as a Word file's are (look.ts), with each sheet's print estimate,
// pages across and down and the scale, and its pages that hold no value or past twenty (printed.ts). --sheet draws one sheet and --range one cell range of it, on a copy where the
// other sheets are hidden and the range is the print area; --pages draws some pages; --zoom draws them larger, for
// small print. No drawing holds a hidden sheet's print area, which LibreOffice draws and Excel does not print.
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
import { columnLetters, formatA1, parseA1 } from "@agentic-office/types";
import { limitOf, type Limit } from "../limit.ts";
import { aoLook, seedOf, type LookView } from "../look.ts";
import { pathsOf } from "@agentic-office/host/state";
import type { Said } from "../verbs.ts";
import { modelOf } from "./layout.ts";
import { printedNote } from "./printed.ts";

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

/**
 * A copy of the workbook with only `only` printing, the others hidden, and `range` as the first one's print area when
 * given; with none named, its visible sheets. Either way no sheet that does not print keeps its print area. null when
 * that copy is the file as it is.
 */
function printingOnly(
  doc: OpenDocument,
  model: WorkbookModel,
  only: readonly SheetModel[] | null,
  range: string | null,
): Uint8Array | null {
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
  const printed = new Set((only ?? []).map((s) => String(model.sheets.indexOf(s))));
  const index = only?.[0] === undefined ? -1 : model.sheets.indexOf(only[0]);
  const splices: XmlSplice[] = [];
  const sheets = kids(t.root, "sheets")[0] ?? -1;
  if (only !== null) {
    kids(sheets, "sheet").forEach((el, k) => {
      if (printed.has(String(k))) splices.push(set(el, "state", "visible"));
      else if (attr(el, "state")?.raw !== "veryHidden") splices.push(set(el, "state", "hidden"));
    });
    const views = kids(t.root, "bookViews")[0];
    for (const view of views === undefined ? [] : kids(views, "workbookView"))
      splices.push(set(view, "activeTab", String(index)), set(view, "firstSheet", String(index)));
    // With no view, the first sheet is the active one, which LibreOffice shows and draws though it is hidden.
    if (views === undefined) {
      const at = t.start[sheets] ?? 0;
      const view = `<bookViews><workbookView activeTab="${index}" firstSheet="${index}"/></bookViews>`;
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
  const own = (el: number): boolean => attr(el, "localSheetId")?.raw === String(index);
  const prints = (el: number): boolean => {
    const k = attr(el, "localSheetId")?.raw;
    return (
      k === undefined || (only === null ? model.sheets[Number(k)]?.state === "visible" : printed.has(k))
    );
  };
  // LibreOffice draws a hidden sheet's print area.
  for (const el of areas.filter((a) => !prints(a))) splices.push({ ...whole(el), text: "" });
  if (range !== null) {
    const area = `<definedName name="_xlnm.Print_Area" localSheetId="${index}">${range}</definedName>`;
    const old = areas.find(own);
    const close = (el: number): number => t.start[t.pair[el] ?? el] ?? 0;
    if (old !== undefined) splices.push({ ...whole(old), text: area });
    else if (names !== undefined)
      splices.push({ from: close(names), to: close(names), text: area });
    else {
      const after = t.start[(t.pair[sheets] ?? sheets) + 1] ?? 0;
      splices.push({ from: after, to: after, text: `<definedNames>${area}</definedNames>` });
    }
  }
  if (splices.length === 0) return null;
  const edited = replaceParts(doc, [{ part: model.part, text: spliceXml(t.source, splices) }]);
  if (!edited.ok) throw new Error(edited.refusal.detail);
  return savePackage(edited.doc);
}

/**
 * Each printing sheet's estimate, "sheet "Items" prints about 2 pages wide and 5 tall at about 62% on Letter", then
 * the notes on its pages that hold no value or that it prints more than twenty (printed.ts).
 */
function estimates(model: WorkbookModel, only: SheetModel | null): string[] {
  const sheets = printing(model).filter((s) => only === null || s === only);
  return [
    ...sheets.map(
      (s) => `sheet ${JSON.stringify(s.name)} ${printPagesText(printPagesOf(model, s))}`,
    ),
    ...sheets.flatMap((s) => printedNote(model, s) ?? []),
    ...sheets.flatMap((s) => unstoredNote(s) ?? []),
  ];
}

const printing = (model: WorkbookModel): SheetModel[] =>
  model.sheets.filter((s) => s.kind === "worksheet" && s.state === "visible" && s.cells.count > 0);

/**
 * The printing sheets this session's saves changed, where the book prints past the first pages and they are not all of
 * it: each one whose part differs from the file as the session first laid it out, or that file did not hold. A look
 * asked for no sheet and no pages draws them alone, so the pages it draws are the ones a save just wrote.
 */
function changedAlone(doc: OpenDocument, model: WorkbookModel, seed: Uint8Array | null): SheetModel[] {
  const was = seed === null ? null : modelOf(seed);
  if (was === null || typeof was === "string") return [];
  const text = (d: OpenDocument, s: SheetModel | undefined): string | null => {
    const r = s?.part === null || s === undefined ? undefined : partXml(d, s.part);
    return r?.ok === true ? r.xml.tokens.source : null;
  };
  const all = printing(model);
  const pages = all.map((s) => printPagesOf(model, s)).reduce((n, e) => n + e.wide * e.tall, 0);
  const changed = all.filter(
    (s) => text(doc, s) !== text(was.doc, was.model.sheets.find((x) => x.name === s.name)),
  );
  return pages <= FIRST_PAGES || changed.length === all.length ? [] : changed;
}

/** Addresses named one by one in a note; past this many the rest are counted. */
const NAMED = 6;

/**
 * The formula cells of a sheet that hold no stored value: the renderer works them out to draw them, so the pages show
 * its working, which the file does not hold.
 */
function unstoredNote(sheet: SheetModel): string | null {
  const at: string[] = [];
  for (const row of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(row))
      if (c.formula !== null && c.cached === null) at.push(`${columnLetters(c.at.col)}${c.at.row}`);
  if (at.length === 0) return null;
  const named = at.slice(0, NAMED).join(", ");
  const more = at.length > NAMED ? ` and ${at.length - NAMED} more` : "";
  const cells = at.length === 1 ? "1 formula cell holds" : `${at.length} formula cells hold`;
  const them = at.length === 1 ? "it" : "them";
  return `sheet ${JSON.stringify(sheet.name)}: ${cells} no stored value (${named}${more}): the pages show what the renderer works out for ${them}, and Excel works ${them} out itself when it opens the file`;
}

/** The sheet and the range asked, or why they name none. */
function placeOf(
  model: WorkbookModel,
  ask: XlsxLookAsk,
): { sheet: SheetModel | null; range: string | null } | string {
  const named = ask.range === undefined ? null : parseA1(ask.range);
  if (named?.ok === false) return `--range ${ask.range} is no cell range: write it as A1:H40`;
  const name = ask.sheet ?? named?.sheet ?? null;
  const shown = model.sheets.filter((s) => s.kind === "worksheet" && s.state === "visible");
  // A range with no sheet named is the one sheet's, where the workbook shows one.
  const only = named !== null && shown.length === 1 ? (shown[0] ?? null) : null;
  const sheet = name === null ? only : (model.sheets.find((s) => s.name === name) ?? null);
  if (name !== null && sheet === null)
    return `no sheet ${JSON.stringify(name)}: the sheets are ${model.sheets.map((s) => s.name).join(", ")}`;
  if (named !== null && sheet === null) {
    const first = shown[0]?.name ?? "Sheet1";
    return `--range ${ask.range} needs its sheet, as the workbook shows ${shown.length}: --sheet ${JSON.stringify(first)} --range ${ask.range} (the sheets are ${shown.map((s) => s.name).join(", ")})`;
  }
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
  // Asked for no sheet and no pages, a book that prints past its first pages draws the sheets the session changed.
  const asked = ask.sheet !== undefined || ask.range !== undefined || ask.pages !== undefined;
  const changed = asked ? [] : changedAlone(doc, model, seedOf(p)?.bytes ?? null);
  const only = changed.length > 0 ? changed : sheet === null ? null : [sheet];
  const names = `${only?.length === 1 ? "sheet" : "sheets"} ${(only ?? []).map((s) => JSON.stringify(s.name)).join(", ")}`;
  const alone = range ?? (only === null ? null : names);
  const why =
    changed.length === 0
      ? []
      : [
          `The book prints more than ${FIRST_PAGES} pages, and a look that names no sheet and no pages draws those this session's saves changed: --pages 1-${FIRST_PAGES} draws the book from its first page.`,
        ];
  const view: LookView = {
    bytes: printingOnly(doc, model, only, range === null ? null : printArea(range)),
    pages,
    zoom,
    of: alone === null ? "" : ` (${alone} alone${changed.length === 0 ? "" : ", which this session's saves changed"})`,
    after: [...estimates(model, sheet), ...why],
  };
  return aoLook(file, out, env, view, limit);
}
