// A workbook made ready to send: what does not show goes where nothing that shows is another one without it, then the
// comments, what its own stores keep of words that no cell holds, and the names and places of those who made it.
import type { OpenDocument } from "@agentic-office/contracts";
import { authored, DEFAULT_LIMITS, decodeAttribute, elementRange, mainDocumentPart, openPackage, packageParts, partBytes, partXml, relationshipsOf, savePackage, type PartEdit } from "@agentic-office/service/core";
import { noteShapes } from "@agentic-office/service/core/refs";
import { readOf, refsIn } from "@agentic-office/service/core/sheet-ops";
import { MAX_COLS, MAX_ROWS, type PartName } from "@agentic-office/types";
import { addressOf } from "../book/address.ts";
import { changeBook } from "../book/change.ts";
import { bookIn } from "../book/open.ts";
import type { BookChange } from "../book/types.ts";
import { NAMED, OWN_VIEW, pivotCopies, shownByMerge, stringsLeft } from "../check/book.ts";
import type { Held } from "../check/types.ts";
import { namesBare, planned, replaced, withoutStrays, type Asked, type Cleaned } from "./copy-office.ts";

type Hidden = Extract<Held, { kind: "hidden" }>;

/** Formulas that give another value each time they are worked out, whatever the workbook holds. */
const MOVING = /\b(?:NOW|TODAY|RAND|RANDBETWEEN|RANDARRAY)\(/iu;
/** Whether every cell that is left shows what it did. */
const isSeenAlike = (changes: readonly BookChange[]): boolean =>
  changes.every((c) => c.kind === "removed" || (c.kind !== "format" && c.empty === undefined && c.held.length === c.holds.length && c.held.every((h, k) => h.shown === c.holds[k]?.shown || MOVING.test(h.formula ?? ""))));

/** How often a part of what does not show is tried without the rest: each takes a save. */
const TRIES = 8;
/** The file without these, last first, but for those that something that shows is worked out from: these go into `stay`. */
async function withoutHidden(file: Uint8Array, hidden: readonly Hidden[], asked: Asked, stay: Set<Held>, tries = { left: TRIES }): Promise<Uint8Array> {
  if (hidden.length === 0) return file;
  const r = tries.left-- <= 0 ? null : await changeBook(file, hidden.map((h) => ({ remove: h.lines[0] ?? "" })), { author: asked.author ?? "ao", now: asked.now, allOrNothing: false });
  if (r?.ok === true && isSeenAlike(r.changes)) {
    // What a chart, a list or a button reads is refused, and the rest goes without it.
    for (const { edit } of r.refused) stay.add(hidden[edit ?? 0] ?? hidden[0] as Hidden);
    return r.file;
  }
  if (r === null || hidden.length === 1) {
    for (const h of hidden) stay.add(h);
    return file;
  }
  const half = hidden.length >> 1;
  return withoutHidden(await withoutHidden(file, hidden.slice(0, half), asked, stay, tries), hidden.slice(half), asked, stay, tries);
}

/** The functions that pass over what a filter or a person hid. */
const PASSES = /^(?:SUBTOTAL|AGGREGATE)$/iu;
/** Whether it cannot go, by a look at the sheets alone: its sheet is protected, a merged cell in it shows beside it, or a formula that shows reads its rows or columns. */
function needed(file: Uint8Array, hidden: readonly Hidden[]): (h: Hidden) => boolean {
  const opened = bookIn(file);
  if (!opened.ok) return () => true;
  const { sheets } = opened.book.model;
  const spans = hidden.flatMap((h) => {
    const sheet = sheets.find((s) => h.cells !== undefined && h.lines[0] === addressOf(s.name, h.cells));
    const [from = 0, to = 0] = h.what === "rows" ? (h.cells ?? "").split(":").map(Number) : (h.cells ?? "").split(":").map((c) => columnOf(c));
    return sheet === undefined ? [] : [{ h, sheet, rows: h.what === "rows" ? [from, to] as const : [1, MAX_ROWS] as const, cols: h.what === "rows" ? [1, MAX_COLS] as const : [from, to] as const }];
  });
  const within = (s: (typeof spans)[number], row: number, col: number): boolean => row >= s.rows[0] && row <= s.rows[1] && col >= s.cols[0] && col <= s.cols[1];
  const stay = new Set<Hidden>(spans.filter((s) => s.sheet.protected).map((s) => s.h));
  for (const sheet of sheets) {
    const own = spans.filter((s) => s.sheet === sheet);
    const shows = shownByMerge(sheet);
    for (const m of sheet.merges) if (shows(m.top, m.left)) for (const s of own) if (within(s, m.top, m.left)) stay.add(s.h);
    for (const row of sheet.cells.rowNumbers())
      for (const cell of sheet.cells.row(row)) {
        if (cell.formula === null || own.some((s) => within(s, row, cell.at.col))) continue;
        const text = cell.formula.stored;
        if (PASSES.test(/^\s*([A-Z]+)\(/iu.exec(text)?.[1] ?? "")) continue;
        for (const ref of refsIn(text)) for (const s of spans) if (!stay.has(s.h) && readOf(ref, { sheet: s.sheet, top: s.rows[0], bottom: s.rows[1], left: s.cols[0], right: s.cols[1] }, sheet.key) !== null) stay.add(s.h);
      }
  }
  // A sheet that a formula reads which shows, or which another such sheet has.
  const reads = new Map(sheets.map((s) => [s.name.toLowerCase(), new Set<string>()] as const));
  for (const sheet of sheets)
    for (const row of sheet.cells.rowNumbers())
      for (const { formula } of sheet.cells.row(row)) for (const { prefix } of formula === null ? [] : refsIn(formula.stored)) if (prefix !== null && prefix.book === null) for (const name of [prefix.first, prefix.last]) if (name !== null) reads.get(sheet.name.toLowerCase())?.add(name.toLowerCase());
  const read = new Set<string>();
  const next = sheets.filter((s) => s.state === "visible").map((s) => s.name.toLowerCase());
  for (let name = next.pop(); name !== undefined; name = next.pop()) for (const to of reads.get(name) ?? []) if (!read.has(to)) { read.add(to); next.push(to); }
  return (h) => stay.has(h) || (h.what === "sheet" && read.has(h.text.toLowerCase()));
}
const columnOf = (letters: string): number => [...letters].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);

const RANK: Readonly<Partial<Record<Hidden["what"], number>>> = { rows: 0, columns: 1, sheet: 2 };
/** From the last row up, so that what goes moves nothing that goes after it. */
const lastFirst = (hidden: readonly Hidden[]): Hidden[] => hidden.toReversed().toSorted((a, b) => (RANK[a.what] ?? 3) - (RANK[b.what] ?? 3));

/** The notes and comments of every sheet, with the boxes they are drawn in, and the list of who wrote them. */
function withoutComments(doc: OpenDocument): OpenDocument {
  const boxes: PartEdit[] = [];
  const bare = planned(doc, (p) => {
    const main = mainDocumentPart(doc);
    for (const r of relationshipsOf(doc, main)) if (/\/person$/u.test(r.type)) p.unrelate(main, r.id);
    for (const { name } of packageParts(doc)) {
      const all = name.endsWith(".rels") ? [] : relationshipsOf(doc, name);
      if (!all.some((r) => /\/(?:comments|threadedComment)$/u.test(r.type))) continue;
      for (const r of all) {
        if (/\/(?:comments|threadedComment)$/u.test(r.type)) p.unrelate(name, r.id);
        if (r.part === null || !r.type.endsWith("/vmlDrawing")) continue;
        const read = partBytes(doc, r.part);
        const text = read?.ok === true ? new TextDecoder().decode(read.bytes) : "";
        const notes = noteShapes(text);
        const left = notes.reduceRight((t, s) => t.slice(0, s.from) + t.slice(s.to), text);
        const t = p.tokens(name);
        const el = Array.from({ length: t.count }, (_, i) => i).find((i) => t.source.startsWith("<legacyDrawing ", t.start[i] ?? 0) && t.source.slice(t.start[i], elementRange(t, i).to).includes(`"${r.id}"`));
        if (/<(?:\w+:)?(?:shape|rect|oval|group|line|roundrect)\b/u.test(left) || el === undefined) boxes.push({ part: r.part, text: left });
        else {
          p.splice(name, { ...elementRange(t, el), text: "" });
          p.unrelate(name, r.id);
        }
      }
    }
  });
  return replaced(bare, boxes);
}

/** The words that no cell holds, out of the list of strings and the copies of pivot tables, whose places stay as they are found by their number. */
function storesBare(file: OpenDocument): OpenDocument {
  const opened = bookIn(savePackage(file));
  if (!opened.ok) throw new Error(`the copy does not read: ${opened.refused.said}`);
  const strings = stringsLeft(opened.book);
  const list = strings[0]?.part;
  const doc = list === undefined ? opened.book.doc : replaced(opened.book.doc, [{ part: list, text: strings.reduceRight((t, s) => `${t.slice(0, s.from)}${emptied(t.slice(s.from, s.to))}${t.slice(s.to)}`, textOf(opened.book.doc, list)) }]);
  return replaced(doc, pivotCopies(opened.book).filter((c) => !c.outside && c.words.length > 0).flatMap(({ parts, words }) => {
    const places = new Map(words.map((w, k) => [w, `(${k + 1})`] as const));
    return parts.map((part, k): PartEdit => {
      const text = textOf(doc, part).replace(/(<(?:\w+:)?s\b[^>]*?\bv=")([^"]*)(")/gu, (all, before: string, v: string, after: string) => {
        const place = places.get(decodeAttribute(v).trim());
        return place === undefined ? all : `${before}${place}${after}`;
      });
      // Excel counts anew as it opens the file.
      return { part, text: k > 0 || /\brefreshOnLoad="1"/u.test(text) ? text : text.replace(/<((?:\w+:)?pivotCacheDefinition)\b/u, '<$1 refreshOnLoad="1"').replace(/(refreshOnLoad="1"[^>]*?) refreshOnLoad="(?:0|false)"/u, "$1") };
    });
  }));
}
/** A string of the list with no words, in the prefix it has. */
const emptied = (si: string): string => {
  const prefix = /^<([\w.-]+:)?/u.exec(si)?.[1] ?? "";
  return `<${prefix}si><${prefix}t></${prefix}t></${prefix}si>`;
};
const textOf = (doc: OpenDocument, part: PartName): string => {
  const read = partXml(doc, part);
  return read?.ok === true ? read.xml.tokens.source : "";
};

/** The folder it was saved in last, which Excel keeps in the workbook's own part. */
const FOLDER = /<mc:AlternateContent\b[^>]*>\s*<mc:Choice\b[^>]*>\s*<x15ac:absPath\b[^>]*\/>\s*<\/mc:Choice>\s*<\/mc:AlternateContent>/u;

/** Without the views that Excel kept for each who shared it, in the workbook and on its sheets, and without who made or refreshed what. */
function peopleBare(doc: OpenDocument): OpenDocument {
  const views = new Set<string>();
  const texts = packageParts(doc).filter((p) => p.xml !== null && p.name.startsWith("/xl/") && !p.name.endsWith(".rels")).map((p) => ({ part: p.name, was: textOf(doc, p.name) }));
  const noViews = texts.map(({ part, was }) => ({
    part,
    was,
    text: was.replace(/<(?:\w+:)?customWorkbookView\b[^>]*?(?:\/>|>.*?<\/(?:\w+:)?customWorkbookView>)/gsu, (view) => {
      if (!OWN_VIEW.test(decodeAttribute(/\bname="([^"]*)"/u.exec(view)?.[1] ?? ""))) return view;
      views.add(/\bguid="([^"]*)"/u.exec(view)?.[1] ?? "");
      return "";
    }),
  }));
  return replaced(doc, noViews.flatMap(({ part, was, text }): PartEdit[] => {
    const sheet = views.size === 0 ? text : text.replace(/<(?:\w+:)?customSheetView\b[^>]*?(?:\/>|>.*?<\/(?:\w+:)?customSheetView>)/gsu, (view) => (views.has(/\bguid="([^"]*)"/u.exec(view)?.[1] ?? "") ? "" : view));
    const bare = NAMED.reduce((t, [of, element, attribute]) => (of.test(part) ? t.replace(new RegExp(`(<(?:\\w+:)?${element}\\b[^>]*?) ${attribute}="[^"]*"`, "gu"), "$1") : t), sheet)
      // "Created by Ann Lark on 3/1/2027", as Excel writes under each scenario.
      .replace(/(<(?:\w+:)?scenario\b[^>]*?) comment="[^"]*"/gu, "$1")
      .replace(/<((?:\w+:)?custom(?:Workbook|Sheet)Views)\b[^>]*>\s*<\/\1>/gu, "");
    return bare === was ? [] : [{ part, text: bare }];
  }));
}

/** Without what each sheet keeps of the printer that it was printed on, which names it and the house's server. */
function printersBare(doc: OpenDocument): OpenDocument {
  const texts = new Map<PartName, string>();
  const bare = planned(doc, (p) => {
    for (const { name } of packageParts(doc))
      for (const r of name.endsWith(".rels") ? [] : relationshipsOf(doc, name)) {
        if (!r.type.endsWith("/printerSettings")) continue;
        p.unrelate(name, r.id);
        texts.set(name, (texts.get(name) ?? textOf(doc, name)).replace(new RegExp(` [\\w.-]+:id="${r.id}"(?=[^<]*?/?>)`, "gu"), ""));
      }
  });
  return replaced(bare, [...texts].map(([part, text]) => ({ part, text })));
}

function withoutNames(doc: OpenDocument, { author, now }: Asked): OpenDocument {
  const main = mainDocumentPart(doc);
  const text = textOf(doc, main);
  return authored(namesBare(printersBare(peopleBare(FOLDER.test(text) ? replaced(doc, [{ part: main, text: text.replace(FOLDER, "") }]) : doc))), author, now);
}

/** The workbook without its comments, its list of changes, the words that only its stores hold, and the names in it. */
export function bareBook(given: OpenDocument, asked: Asked): Cleaned {
  let doc = given;
  if (!asked.keep.has("comments")) doc = withoutComments(doc);
  if (asked.changes !== "keep") {
    const main = mainDocumentPart(doc);
    const own = relationshipsOf(doc, main).filter((r) => /\/(?:revisionHeaders|usernames)$/u.test(r.type));
    doc = planned(doc, (p) => own.forEach((r) => p.unrelate(main, r.id)));
  }
  if (!asked.keep.has("hidden")) doc = storesBare(doc);
  if (!asked.keep.has("names")) doc = withoutNames(doc, asked);
  const { doc: last, signed } = withoutStrays(doc);
  return { bytes: savePackage(last), signed };
}

export async function cleanBook(given: Uint8Array, holds: readonly Held[], asked: Asked): Promise<Cleaned> {
  const hidden = holds.filter((h) => h.kind === "hidden");
  const stay = new Set<Held>(asked.keep.has("hidden") ? hidden : hidden.filter(needed(given, hidden)));
  const opened = openPackage(await withoutHidden(given, lastFirst(hidden.filter((h) => !stay.has(h))), asked, stay), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!opened.ok) throw new Error(`the copy does not read: ${opened.refusal.detail}`);
  return { ...bareBook(opened.doc, asked), hidden: { went: new Set(hidden.filter((h) => !stay.has(h))), stay } };
}
