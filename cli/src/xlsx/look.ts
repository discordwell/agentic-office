// ao look on a workbook: its printed pages drawn as a Word file's are (look.ts), with each sheet's print estimate,
// pages across and down and the scale, and its pages that hold no value or past twenty (printed.ts). --sheet draws one sheet and --range one cell range of it, on a copy where the
// other sheets are hidden and the range is the print area; --pages draws some pages; --zoom draws them larger, for
// small print. No drawing holds a hidden sheet's print area, which LibreOffice draws and Excel does not print.
import { existsSync, readFileSync } from "node:fs";
import { printPagesText, type OpenDocument } from "@agentic-office/contracts";
import { escapeText, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import { acrossText, printEstimate, printPagesOf, wrapText } from "@agentic-office/service/core/printing";
import { printingOnly } from "@agentic-office/service/core/sheet-write";
import { mergeNote, otherHeading, printsSmall, smallPrint, withoutCause } from "@agentic-office/service/ao/xlsx";
import { lackedOf } from "@agentic-office/service/print";
import type { SheetModel, WorkbookModel } from "@agentic-office/service/core/sml";
import { columnLetters, formatA1, parseA1 } from "@agentic-office/types";
import { drawerOf } from "../drawer.ts";
import { limitOf, type Limit } from "../limit.ts";
import { aoLook, seedOf, type LookView } from "../look.ts";
import { pathsOf } from "@agentic-office/host/state";
import type { Said } from "../verbs.ts";
import { bookBegan } from "./began.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { printedNote, rangeNote } from "./printed.ts";
import { ZOOM_TAKES, zoomOf } from "../zoom.ts";

export interface XlsxLookAsk {
  readonly sheet?: string | undefined;
  readonly range?: string | undefined;
  readonly pages?: string | undefined;
  readonly zoom?: string | undefined;
  /** "office": the person's own program draws it (drawer.ts). */
  readonly in?: string | undefined;
  /** Why that program, asked once, opens nothing now. */
  readonly stuck?: string;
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
 * Each printing sheet's estimate, "sheet "Items" prints about 2 pages wide and 5 tall at about 62% on Letter", then
 * the way out of one too small to read, and the notes on its pages that show another table's heading, on merged cells
 * too narrow for their title, and on pages that hold no value or that it prints more than twenty of (printed.ts).
 */
function estimates(model: WorkbookModel, only: SheetModel | null, whole: boolean, began: () => WorkbookModel | null): string[] {
  const sheets = printing(model).filter((s) => only === null || s === only);
  return [
    ...sheets.map((s) => `sheet ${JSON.stringify(s.name)} ${printsText(model, s)}`),
    ...sheets.flatMap((s) => (printsSmall(model, s) === null ? [] : [smallPrint(model, s, null, s.charts.length === 0 ? null : began())])),
    ...sheets.flatMap((s) => otherHeading(model, s) ?? []),
    ...sheets.flatMap((s) => mergeNote(model, s) ?? []),
    ...sheets.flatMap((s) => printedNote(model, s, whole) ?? []),
    ...sheets.flatMap((s) => unstoredNote(s) ?? []),
  ];
}

/**
 * How a sheet prints, with the way out of a text that sets its width in a receipt's words: its lines, else a wrap. The
 * flag of one too small to read says what sets its width.
 */
function printsText(model: WorkbookModel, s: SheetModel): string {
  const [p, e] = [printPagesOf(model, s), printEstimate(model, s)];
  if (printsSmall(model, s) === "flag") return printPagesText(withoutCause(p));
  const wrap = e.spill === null ? "" : `${wrapText(e.spill)}, ${acrossText(e.bare)}`;
  return printPagesText(e.spill === null ? p : { ...p, split: p.split ?? wrap });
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
  const lacked = new Set<string>();
  for (const row of sheet.cells.rowNumbers())
    for (const c of sheet.cells.row(row)) {
      if (c.formula === null || c.cached !== null) continue;
      at.push(`${columnLetters(c.at.col)}${c.at.row}`);
      for (const f of lackedOf(c.formula)) lacked.add(f);
    }
  if (at.length === 0) return null;
  const named = at.slice(0, NAMED).join(", ");
  const more = at.length > NAMED ? ` and ${at.length - NAMED} more` : "";
  const cells = at.length === 1 ? "1 formula cell holds" : `${at.length} formula cells hold`;
  const them = at.length === 1 ? "it" : "them";
  const nameless =
    lacked.size === 0
      ? ""
      : `; the renderer has no ${[...lacked].join(", ")}, so a cell that calls it, or reads one that does, shows #NAME? here and not in Excel`;
  return `sheet ${JSON.stringify(sheet.name)}: ${cells} no stored value (${named}${more}): the pages show what the renderer works out for ${them}, and Excel works ${them} out itself when it opens the file${nameless}`;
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

/** The workbook with only `only` printing and `range` the first one's print area, or its visible sheets; null: as it is. */
function copyOf(
  doc: OpenDocument,
  model: WorkbookModel,
  only: readonly SheetModel[] | null,
  range: string | null,
): Uint8Array | null {
  const printed = only === null ? null : only.map((s) => model.sheets.indexOf(s));
  const edit = printingOnly(
    doc,
    model,
    printed,
    range === null ? null : { index: printed?.[0] ?? -1, text: range },
  );
  if (edit === null) return null;
  const edited = replaceParts(doc, [edit]);
  if (!edited.ok) throw new Error(edited.refusal.detail);
  return savePackage(edited.doc);
}

/** What the copy that prints one range alone says of the pages it leaves out (printed.ts). */
function rangeNotes(copy: Uint8Array | null, sheet: SheetModel | null, range: string | null): string[] {
  const read = range === null || copy === null ? null : modelOf(copy);
  if (range === null || read === null || typeof read === "string") return [];
  const its = read.model.sheets.find((s) => s.name === sheet?.name);
  return its === undefined ? [] : [rangeNote(read.model, its, range) ?? []].flat();
}

export async function xlsxLook(
  file: string,
  out: string | null,
  env: NodeJS.ProcessEnv,
  ask: XlsxLookAsk,
  limit: Limit = limitOf(env),
): Promise<Said> {
  const p = pathsOf(file);
  if (!existsSync(p.file)) return { exit: 2, text: `ao: no file ${p.file}` };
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
  const zoom = zoomOf(ask.zoom);
  if (zoom === null) return said(ZOOM_TAKES);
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
  const inOffice = ask.in !== undefined;
  const by = drawerOf(p.file, env, limit, inOffice, ask.stuck);
  // Excel itself says how the sheets print, and leaves the hidden ones out.
  const excel = typeof by !== "string" && by.own !== null;
  const copy = excel && only === null ? null : copyOf(doc, model, only, range === null ? null : printArea(range));
  const view: LookView = {
    bytes: copy,
    pages,
    zoom,
    of: alone === null ? "" : ` (${alone} alone${changed.length === 0 ? "" : ", which this session's saves changed"})`,
    after: [...(excel ? [] : estimates(model, sheet, range === null, () => bookBegan(p))), ...rangeNotes(copy, sheet, range), ...why],
    inOffice,
    ...(ask.stuck === undefined ? {} : { stuck: ask.stuck }),
    again: (stuck) => xlsxLook(file, out, env, { ...ask, stuck }, limit),
  };
  return aoLook(file, out, env, view, limit);
}
