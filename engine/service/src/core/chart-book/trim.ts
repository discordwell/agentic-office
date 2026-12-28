// The workbook behind a chart with nothing in it that the chart is not drawn from. It is put together anew from the cells
// that the chart reads, so that nothing else can stay: no other sheet, cell, name, comment, property or link to a file. A
// formula stays where all it reads does, and gives way to its value elsewhere. A chart in a file holds beside its figures
// what a filter keeps out of it, which goes with the cells it would come back from.
import type { OpenDocument } from "@agentic-office/contracts";
import { MAX_COLS, MAX_ROWS, columnLetters, type PartName } from "@agentic-office/types";
import { cellPoint, openEmbedded, type EmbeddedBook } from "../charts/index.ts";
import { CONTENT_TYPES_PART, DEFAULT_LIMITS, mainDocumentPart, openPackage, packageParts, partXml, relationshipsOf, relationshipsPartOf, replaceParts, savePackage, withoutParts, type PartEdit } from "../opc/index.ts";
import { readOf, refsIn } from "../sheet-ops/sort/reads.ts";
import { readWorkbook, type CellModel, type SheetModel } from "../sml/index.ts";
import { childElements, elementRange, localName, tagName } from "../xml/access.ts";
import { escapeAttribute, escapeText } from "../xml/escape.ts";
import { spliceXml } from "../xml/patch.ts";
import { areasDrawn, chartBookOf, type Drawn } from "./drawn.ts";

export type Trimmed =
  /** `sheets`, `cells`: how many went; `more`: names, comments or properties went. `doc` is the one given where nothing did. */
  | { readonly ok: true; readonly doc: OpenDocument; readonly sheets: number; readonly cells: number; readonly more: boolean }
  | { readonly ok: false; readonly why: "no_workbook" | "unread"; readonly said: string };

const CHART = /\/charts?\/[^/]*\.xml$/iu;
/** What a workbook is not read without. */
const KEPT = /\/(?:worksheet|styles|theme)$/u;

/** The file with the workbook behind this chart of it trimmed to what the charts of that workbook draw. */
export function chartTrimmed(doc: OpenDocument, chart: PartName): Trimmed {
  const part = chartBookOf(doc, chart);
  if (part === null) return { ok: false, why: "no_workbook", said: "its figures come from no workbook in the file" };
  const book = openEmbedded(doc, part);
  if (typeof book === "string") return { ok: false, why: "unread", said: `its workbook does not open: ${book}` };
  const charts = packageParts(doc).flatMap(({ name }) => (CHART.test(name) && chartBookOf(doc, name) === part ? [name] : []));
  const bare = charts.map((name) => ({ name, text: withoutFiltered(doc, name) }));
  const first = replaceParts(doc, bare.flatMap(({ name, text }) => (text === null ? [] : [{ part: name, text }])));
  if (!first.ok) return { ok: false, why: "unread", said: first.refusal.detail };
  const read = charts.map((name) => areasDrawn(first.doc, name));
  const [other] = read.flatMap((r) => r.unread);
  if (other !== undefined) return { ok: false, why: "unread", said: `it is drawn from ${other}, which names no cells by their address` };
  const drawn = read.flatMap((r) => r.areas);
  const made = trimmedBook(book, drawn);
  if (typeof made === "string") return { ok: false, why: "unread", said: made };
  if (made.bytes === null) return { ok: true, doc: first.doc === doc ? doc : first.doc, sheets: 0, cells: 0, more: bare.some((b) => b.text !== null) };
  const last = replaceParts(first.doc, [{ part, bytes: made.bytes }]);
  return last.ok ? { ok: true, doc: last.doc, sheets: made.sheets, cells: made.cells, more: made.more } : { ok: false, why: "unread", said: last.refusal.detail };
}

/** The chart's part without the series, categories and ranges that a filter keeps out of it; null where it has none. */
function withoutFiltered(doc: OpenDocument, chart: PartName): string | null {
  const x = partXml(doc, chart);
  if (x?.ok !== true || !/<c15:(?:filtered|fullRef|levelRef|formulaRef)/u.test(x.xml.text)) return null;
  const t = x.xml.tokens;
  const goes: number[] = [];
  const walk = (el: number): void => {
    for (const c of childElements(t, el)) {
      const isFilter = localName(tagName(t, c)) === "ext" && childElements(t, c).some((k) => /^(?:filtered|fullRef|levelRef|formulaRef)/u.test(localName(tagName(t, k))));
      if (isFilter) goes.push(c);
      else walk(c);
    }
  };
  walk(t.root);
  // An extLst holds one ext at least.
  const lists = new Set(goes.map((c) => t.parent[c] ?? c));
  const out = [...lists].flatMap((list) => {
    const own = childElements(t, list);
    return own.every((c) => goes.includes(c)) ? [list] : own.filter((c) => goes.includes(c));
  });
  return out.length === 0 ? null : spliceXml(t.source, out.map((el) => ({ ...elementRange(t, el), text: "" })));
}

const isEmpty = (c: CellModel): boolean => c.formula === null && c.input.kind === "empty" && c.cached === null;

function trimmedBook(book: EmbeddedBook, drawn: readonly Drawn[]): { readonly bytes: Uint8Array | null; readonly sheets: number; readonly cells: number; readonly more: boolean } | string {
  const { doc, model } = book;
  const areasOf = (s: SheetModel) => drawn.flatMap((d) => (d.sheet === s.name.toLowerCase() ? [d.area] : []));
  const isDrawn = (s: SheetModel, row: number, col: number): boolean => areasOf(s).some((a) => row >= a.top && row <= a.bottom && col >= a.left && col <= a.right);
  const own = model.sheets.filter((s) => areasOf(s).length > 0 && s.part !== null && s.kind !== "chartsheet");
  if (own.length === 0) return "none of the sheets it names is in its workbook";
  const cellsOf = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => [...s.cells.row(r)]).filter((c) => !isEmpty(c));
  const cells = model.sheets.flatMap((s) => cellsOf(s).filter((c) => !isDrawn(s, c.at.row, c.at.col))).length;

  /** Whether each cell that a formula reads is one that stays. */
  const staysWhole = (s: SheetModel, f: NonNullable<CellModel["formula"]>): boolean =>
    f.parsed && f.volatile !== "indirect" && ["plain", "shared_master", "shared_follower"].includes(f.storage) &&
    refsIn(f.stored).every((ref) =>
      own.some((o) => {
        const r = readOf(ref, { sheet: o, top: 1, bottom: MAX_ROWS, left: 1, right: MAX_COLS }, s.key);
        if (r === null || (r.last - r.first + 1) * (r.right - r.left + 1) > 10_000) return false;
        for (let row = r.first; row <= r.last; row++) for (let col = r.left; col <= r.right; col++) if (!isDrawn(o, row, col)) return false;
        return true;
      }),
    );
  const cellXml = (s: SheetModel, c: CellModel): string => {
    const at = `r="${columnLetters(c.at.col)}${c.at.row}" s="${c.xf}"`;
    const v = c.cached ?? (c.input.kind === "number" || c.input.kind === "text" ? c.input : null);
    const formula = c.formula !== null && staysWhole(s, c.formula) ? `<f>${escapeText(c.formula.stored)}</f>` : "";
    if (v === null) return `<c ${at}>${formula}</c>`;
    switch (v.kind) {
      case "number":
        return `<c ${at}>${formula}<v>${v.n}</v></c>`;
      case "bool":
        return `<c ${at} t="b">${formula}<v>${v.b ? 1 : 0}</v></c>`;
      case "error":
        return `<c ${at} t="e">${formula}<v>${escapeText(v.e)}</v></c>`;
      case "text":
        return formula === "" ? `<c ${at} t="inlineStr"><is><t xml:space="preserve">${escapeText(v.s)}</t></is></c>` : `<c ${at} t="str">${formula}<v>${escapeText(v.s)}</v></c>`;
    }
  };

  const main = mainDocumentPart(doc);
  const text = partXml(doc, main);
  const source = text?.ok === true ? text.xml.text : "";
  const uri = (of: RegExp): string => of.exec(source)?.[1] ?? "";
  const [sml, rel] = [uri(/xmlns(?::\w+)?="([^"]*spreadsheetml[^"]*)"/u), uri(/xmlns(?::\w+)?="([^"]*officeDocument[^"]*relationships)"/u)];
  const rels = relationshipsOf(doc, main);
  const idOf = (s: SheetModel): string => rels.find((r) => r.part === s.part)?.id ?? "";
  if (sml === "" || rel === "" || own.some((s) => idOf(s) === "")) return "its workbook does not read";
  const quoted = (v: string): string => `"${escapeAttribute(v, '"')}"`;
  const sheetXml = (s: SheetModel): string => {
    const areas = areasOf(s);
    const cols = [...s.cols].filter(([n, p]) => (p.hidden || p.size !== null) && areas.some((a) => n >= a.left && n <= a.right)).toSorted((a, b) => a[0] - b[0]);
    const rows = s.cells.rowNumbers().flatMap((r) => {
      const inIt = [...s.cells.row(r)].filter((c) => !isEmpty(c) && isDrawn(s, r, c.at.col));
      return inIt.length === 0 ? [] : [`<row r="${r}"${s.rows.get(r)?.hidden === true ? ' hidden="1"' : ""}>${inIt.map((c) => cellXml(s, c)).join("")}</row>`];
    });
    const widths = cols.map(([n, p]) => `<col min="${n}" max="${n}" width="${p.size ?? 9.140625}" customWidth="1"${p.hidden ? ' hidden="1"' : ""}/>`).join("");
    return `<worksheet xmlns=${quoted(sml)}>${widths === "" ? "" : `<cols>${widths}</cols>`}<sheetData>${rows.join("")}</sheetData></worksheet>`;
  };
  const shown = own.some((s) => s.state === "visible");
  const tabs = own.map((s, k) => `<sheet name=${quoted(s.name)} sheetId="${k + 1}"${s.state === "visible" || (!shown && k === 0) ? "" : ` state="${s.state}"`} r:id=${quoted(idOf(s))}/>`).join("");
  const kept = rels.filter((r) => r.part !== null && KEPT.test(r.type) && (!r.type.endsWith("/worksheet") || own.some((s) => s.part === r.part)));
  const listed = (all: typeof rels, from: string): string => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${all.map((r) => `<Relationship Id=${quoted(r.id)} Type=${quoted(r.type)} Target=${quoted(`${from}${r.part ?? r.target}`)}/>`).join("")}</Relationships>`;
  const parts = new Set<string>([CONTENT_TYPES_PART, relationshipsPartOf(null), main, relationshipsPartOf(main), ...kept.map((r) => String(r.part))]);
  const gone = packageParts(doc).filter((p) => !parts.has(p.name)).map((p) => p.name);
  const more = gone.some((name) => !/\/(?:worksheets\/|sharedStrings|calcChain)/u.test(name)) || model.names.length > 0 || own.some((s) => s.tables.length > 0);
  const sheets = model.sheets.length - own.length;
  if (sheets === 0 && cells === 0 && !more) return { bytes: null, sheets, cells, more };
  const types = partXml(doc, CONTENT_TYPES_PART);
  const edits: PartEdit[] = [
    { part: CONTENT_TYPES_PART, text: (types?.ok === true ? types.xml.text : "").replace(/<Override\b[^>]*?\bPartName="([^"]*)"[^>]*?(?:\/>|>\s*<\/Override>)/gu, (all, name: string) => (parts.has(name) ? all : "")) },
    { part: relationshipsPartOf(null), text: listed(relationshipsOf(doc, null).filter((r) => r.part === main), "") },
    { part: relationshipsPartOf(main), text: listed(kept, "") },
    { part: main, text: `<workbook xmlns=${quoted(sml)} xmlns:r=${quoted(rel)}><workbookPr${model.date1904 ? ' date1904="1"' : ""}/><bookViews><workbookView/></bookViews><sheets>${tabs}</sheets></workbook>` },
    ...own.flatMap((s) => (s.part === null ? [] : [{ part: s.part, text: sheetXml(s) }])),
  ];
  const wrote = replaceParts(doc, edits);
  const last = wrote.ok ? withoutParts(wrote.doc, gone) : wrote;
  if (!last.ok) return `it does not save: ${last.refusal.detail}`;
  const bytes = savePackage(last.doc);
  // What the chart is drawn from has to be there as it was.
  const again = openPackage(bytes, DEFAULT_LIMITS, ["spreadsheet"]);
  const now = again.ok ? readWorkbook(again.doc) : null;
  const isSame = (s: SheetModel): boolean => {
    const its = now?.ok === true ? now.model.sheets.find((x) => x.name === s.name) : undefined;
    return its !== undefined && cellsOf(s).every((c) => !isDrawn(s, c.at.row, c.at.col) || cellPoint(its.cells.get(c.at.row, c.at.col)) === cellPoint(c));
  };
  return own.every(isSame) ? { bytes, sheets, cells, more } : "its cells do not read back as they were";
}
