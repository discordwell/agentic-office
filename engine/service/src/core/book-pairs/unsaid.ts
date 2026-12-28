// What of two versions of a workbook differs that no line has a word for: pictures, a sheet's protection, its groups of
// rows, how it shows on the screen. Whoever compares the two is told that there is something, and on which sheet.
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { partBytes, relationshipsOf } from "../opc/index.ts";
import { descendantsNamed } from "../refs/parts/xml.ts";
import { attrAt, childNamed, childrenNamed, roundTokens, tokensOf } from "../refs/sheet-xml.ts";
import { elementAlone, rowsNotIn, type CellModel, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { relOfType } from "../sml/book-parts.ts";
import { attributesOf, childElements, decodeAttribute, localName, tagName, textContent, type XmlTokens } from "../xml/index.ts";
import type { BookDiff, SheetDiff } from "./diff.ts";
import { isSame } from "./settings.ts";
import { rowsOfNow } from "./sheet-map.ts";
import { signOf } from "./signs.ts";
import { thingsOf } from "./things.ts";

export type UnsaidKind = "pictures" | "protection" | "groups" | "breaks" | "screen" | "table_looks" | "messages" | "resolved" | "words" | "book_protection";
export interface Unsaid {
  readonly kind: UnsaidKind;
  /** The sheet in the newer file; null for the workbook. */
  readonly sheet: string | null;
}
interface File {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}

/** An element by its names, attributes and texts; `past`: attributes left out. */
function said(t: XmlTokens, el: number | undefined, past: RegExp = /^$/u): string {
  if (el === undefined) return "";
  const attrs = attributesOf(t, el).filter((a) => !/^xmlns|:/u.test(a.name) && !past.test(a.name)).map((a) => `${a.name}=${decodeAttribute(a.raw)}`).sort();
  const kids = childElements(t, el);
  return `${localName(tagName(t, el))}[${attrs.join()}](${kids.length > 0 ? kids.map((k) => said(t, k, past)).join("") : textContent(t, el)})`;
}

/** The pictures and shapes of a sheet but its charts, each by its words, the bytes of its picture and, `isStill`, the cells it is over. */
function shapesOf(doc: OpenDocument, s: SheetModel, isStill: boolean): string[] {
  const drawing = s.part === null ? null : (relOfType(relationshipsOf(doc, s.part), "drawing")?.part ?? null);
  if (drawing === null) return [];
  const t = tokensOf(doc, drawing);
  const rels = relationshipsOf(doc, drawing);
  const sizeOf = (part: PartName | null | undefined): number => { const b = part == null ? undefined : partBytes(doc, part); return b?.ok === true ? b.bytes.length : 0; };
  const over = (el: number): string => {
    let anchor = el;
    while (anchor > 0 && !localName(tagName(t, anchor)).endsWith("Anchor")) anchor = t.parent[anchor] ?? -1;
    const corner = (name: string): string => { const at = childNamed(t, anchor, name); return at === undefined ? "" : ["row", "col"].map((axis) => { const x = childNamed(t, at, axis); return x === undefined ? "" : textContent(t, x); }).join(); };
    return isStill ? `${corner("from")}:${corner("to")}` : "";
  };
  return ["pic", "sp", "cxnSp"].flatMap((name) =>
    descendantsNamed(t, name).map((el) => {
      const embedded = descendantsNamed(t, "blip", el).flatMap((b) => attributesOf(t, b).filter((a) => a.name.endsWith(":embed")).map((a) => sizeOf(rels.find((r) => r.id === decodeAttribute(a.raw))?.part)));
      const words = descendantsNamed(t, "t", el).map((x) => textContent(t, x)).join("\n");
      return `${name} ${over(el)} ${embedded.join()} ${words}`;
    }),
  ).sort();
}

/** How a sheet shows on the screen: its tab's colour, its grid, its zoom. */
function screenOf(t: XmlTokens): string {
  const pr = childNamed(t, t.root, "sheetPr");
  const views = childNamed(t, t.root, "sheetViews");
  const view = views === undefined ? undefined : childNamed(t, views, "sheetView");
  const usual: Readonly<Record<string, string>> = { showGridLines: "1", showRowColHeaders: "1", showZeros: "1", rightToLeft: "0", zoomScale: "100", view: "normal" };
  const own = Object.entries(usual).map(([name, as]) => { const v = view === undefined ? as : (attrAt(t, view, name)?.value ?? as); return v === "true" ? "1" : v === "false" ? "0" : v; });
  return JSON.stringify([pr === undefined ? "" : said(t, childNamed(t, pr, "tabColor")), own]);
}

/** The groups of rows and columns, each line with its depth, where the lines are in the newer sheet. */
function groupsOf(s: SheetModel, d: SheetDiff | null): string {
  const out: string[] = [];
  for (const axis of ["rows", "cols"] as const) {
    const lines: [number, number][] = [];
    for (const [n, p] of s[axis]) {
      const at = p.outline === 0 ? null : d === null ? n : d.map[axis].to(n);
      if (at !== null) lines.push([at, p.outline]);
    }
    out.push(JSON.stringify(lines.sort((x, y) => x[0] - y[0])));
  }
  return out.join();
}

/** After which rows and columns somebody set a page to end. */
function breaksOf(s: SheetModel, t: XmlTokens, d: SheetDiff | null): string {
  const holder = childNamed(t, t.root, "colBreaks");
  const cols = (holder === undefined ? [] : childrenNamed(t, holder, "brk")).filter((el) => /^(?:1|true)$/u.test(attrAt(t, el, "man")?.value ?? "")).map((el) => Number(attrAt(t, el, "id")?.value ?? 0));
  const led = (lines: readonly number[], axis: "rows" | "cols"): number[] => lines.flatMap((n) => (d === null ? n : (d.map[axis].to(n) ?? []))).sort((a, b) => a - b);
  return JSON.stringify([led(s.breaks, "rows"), led(cols, "cols")]);
}

const ITEMS = new WeakMap<XmlTokens, readonly number[]>();
/** The runs of a cell's text where parts of it have looks of their own. */
function runsOf({ doc, model }: File, s: SheetModel, c: CellModel): string {
  const alone = !c.rich || s.part === null ? undefined : elementAlone(doc, s, c.at);
  if (alone === undefined) return "";
  const { t, el: cell } = alone;
  const own = childNamed(t, cell, "is");
  // Kept in the cell or in the table of texts, the runs are the same.
  const runs = (of: XmlTokens, el: number | undefined): string => (el === undefined ? "" : childElements(of, el).filter((k) => localName(tagName(of, k)) === "r").map((k) => said(of, k)).join(""));
  if (own !== undefined) return runs(t, own);
  const v = childNamed(t, cell, "v");
  if (v === undefined || model.strings.part === null) return "";
  const sst = tokensOf(doc, model.strings.part);
  const items = ITEMS.get(sst) ?? childrenNamed(sst, sst.root, "si");
  ITEMS.set(sst, items);
  return runs(sst, items[Number(textContent(t, v))]);
}
/** Whether a cell with the words it had shows some of them otherwise, as one made bold. */
const isWordedElsewise = (old: File, now: File, s: SheetDiff): boolean =>
  rowsNotIn(s.now.cells, s.old.cells).some((r) => {
    if (s.now.cells.same(r) === s.old.cells.same(r)) return false;
    return s.now.cells.row(r).some((c) => {
      const [was, col] = [rowsOfNow(s.map, c.at.col).from(r), s.map.cols.from(c.at.col)];
      const had = was === null || col === null ? undefined : s.old.cells.get(was, col);
      return had !== undefined && (c.rich || had.rich) && signOf(c) === signOf(had) && runsOf(old, s.old, had) !== runsOf(now, s.now, c);
    });
  });

/** What a protected sheet or workbook lets nobody do; a password only as one that is there. "" for one that locks nothing. */
const lockOf = (t: XmlTokens, name: string): string => {
  const el = childNamed(t, t.root, name);
  const locks = ["sheet", "lockStructure", "lockWindows"].some((a) => /^(?:1|true)$/u.test((el === undefined ? undefined : attrAt(t, el, a)?.value) ?? ""));
  return el === undefined || !locks ? "" : `${said(t, el, /^(?:password|hashValue|saltValue|spinCount|algorithmName|workbook\w+|revisions\w+)$/u)}${["password", "hashValue", "workbookPassword", "workbookHashValue"].some((a) => attrAt(t, el, a) !== null)}`;
};

/** What a list of choices says to who types, and to who types something else. */
const messagesOf = (t: XmlTokens): string[] => {
  const list = childNamed(t, t.root, "dataValidations");
  return (list === undefined ? [] : childrenNamed(t, list, "dataValidation")).map((el) => ["errorTitle", "error", "promptTitle", "prompt", "errorStyle"].map((a) => attrAt(t, el, a)?.value ?? "").join("\n")).filter((x) => x.trim() !== "").sort();
};

const resolvedIn = (doc: OpenDocument, s: SheetModel): string[] => {
  const part = s.part === null ? undefined : relOfType(relationshipsOf(doc, s.part), "threadedComment")?.part;
  if (part == null) return [];
  const t = tokensOf(doc, part);
  return childrenNamed(t, t.root, "threadedComment").filter((el) => attrAt(t, el, "done")?.value === "1").map((el) => attrAt(t, el, "id")?.value ?? "").sort();
};

/** What differs between the files of `d` beside its lines. */
export function unsaidIn(old: File, now: File, d: BookDiff): Unsaid[] {
  // Another program writes how things show in its own way; what somebody locks, puts in or parts it leaves as it was.
  const isAnew = !isSame(old.model.savedBy, now.model.savedBy);
  const out: Unsaid[] = [];
  const things = thingsOf(d);
  for (const s of d.sheetsKept) {
    if (s.old.part === null || s.now.part === null) continue;
    const [a, b] = [roundTokens(old.doc, s.old.part), roundTokens(now.doc, s.now.part)];
    const tell = (kind: UnsaidKind, was: unknown, is: unknown): void => { if (!isSame(was, is)) out.push({ kind, sheet: s.now.name }); };
    // Where lines moved, a picture went with them as the program that moved them has it.
    const isStill = s.map.rows.same && s.map.cols.same && s.strips.length === 0;
    const [had, has] = [shapesOf(old.doc, s.old, isStill), shapesOf(now.doc, s.now, isStill)];
    // One that another program packs anew has other bytes.
    if (!isAnew) tell("pictures", had, has);
    // What it keeps none of is told as lost.
    else if (has.length > had.length) tell("pictures", had.length, has.length);
    tell("protection", isAnew ? lockOf(a, "sheetProtection") === "" : lockOf(a, "sheetProtection"), isAnew ? lockOf(b, "sheetProtection") === "" : lockOf(b, "sheetProtection"));
    tell("groups", groupsOf(s.old, s), groupsOf(s.now, null));
    tell("breaks", breaksOf(s.old, a, s), breaksOf(s.now, b, null));
    if (isAnew) continue;
    tell("screen", screenOf(a), screenOf(b));
    tell("messages", messagesOf(a), messagesOf(b));
    tell("words", false, isWordedElsewise(old, now, s));
    tell("resolved", resolvedIn(old.doc, s.old), resolvedIn(now.doc, s.now));
    const looks = (f: File, of: SheetModel): string[] => of.tables.map((x) => { const t = tokensOf(f.doc, x.part); const filter = childNamed(t, t.root, "autoFilter"); return `${said(t, childNamed(t, t.root, "tableStyleInfo"))}${filter === undefined ? "" : childElements(t, filter).map((k) => said(t, k)).join("")}`; });
    if ((things.sheets.get(s)?.tables ?? []).every((x) => x.old !== null && x.now !== null)) tell("table_looks", looks(old, s.old), looks(now, s.now));
  }
  const [x, y] = [tokensOf(old.doc, old.model.part), tokensOf(now.doc, now.model.part)];
  const [m, n] = [lockOf(x, "workbookProtection"), lockOf(y, "workbookProtection")];
  if (isAnew ? (m === "") !== (n === "") : m !== n) out.push({ kind: "book_protection", sheet: null });
  return out;
}
