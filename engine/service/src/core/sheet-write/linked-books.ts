// What a workbook remembers of another one its formulas read, written anew from that workbook, as Excel does when both
// are open and the links are brought up to date: the cells that formulas read, the names they use, and its sheets. A
// workbook that no formula read before gets a link of its own.
import type { CellValue, OpenDocument } from "@agentic-office/contracts";
import { columnLetters, type Area, type PartName } from "@agentic-office/types";
import { valueXml } from "../calc/cells.ts";
import { fileName } from "../calc/linked.ts";
import { tokenizeFormula, type Prefix, type Target } from "../formula/index.ts";
import { partXml, registryEdits, relationshipsEdit, XML_DECLARATION, type PartEdit } from "../opc/index.ts";
import type { LinkedBook, SheetModel, WorkbookModel } from "../sml/index.ts";
import { childElements, elementRange, escapeText, localName, spliceXml, tagName, type XmlSplice } from "../xml/index.ts";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml";

/** Another workbook, by the name of its file. */
export interface OtherBook {
  readonly file: string;
  readonly model: WorkbookModel;
}
interface Reads {
  /** The cells read of each sheet, by its name in small letters. */
  readonly cells: Map<string, Area[]>;
  readonly names: Set<string>;
  /** Sheets that are read and that the workbook has not. */
  readonly lost: Set<string>;
}

const quoted = (s: string): string => escapeText(s).replaceAll('"', "&quot;");
const sheetIn = (model: WorkbookModel, name: string): SheetModel | undefined => model.sheets.find((s) => s.name.toLowerCase() === name.toLowerCase());

function areaOf(t: Target, sheet: SheetModel): Area | null {
  const { used } = sheet;
  if (used === null) return null;
  const area = t.kind === "cell" ? { top: t.a.row.n, bottom: t.a.row.n, left: t.a.col.n, right: t.a.col.n } : t.kind === "area" ? { top: t.a.row.n, bottom: t.b.row.n, left: t.a.col.n, right: t.b.col.n } : t.kind === "rows" ? { top: t.a.n, bottom: t.b.n, left: 1, right: used.right } : t.kind === "cols" ? { top: 1, bottom: used.bottom, left: t.a.n, right: t.b.n } : null;
  return area === null ? null : { top: Math.min(area.top, area.bottom), bottom: Math.min(Math.max(area.top, area.bottom), Math.max(used.bottom, area.top)), left: Math.min(area.left, area.right), right: Math.min(Math.max(area.left, area.right), Math.max(used.right, area.left)) };
}

/** What `formulas` read of the workbook that `isIt` says a prefix names. */
function readsOf(formulas: Iterable<string>, isIt: (book: string) => boolean, other: WorkbookModel): Reads {
  const out: Reads = { cells: new Map(), names: new Set(), lost: new Set() };
  const take = (p: Prefix, t: Target): void => {
    const sheet = p.first === null ? undefined : sheetIn(other, p.first);
    if (sheet === undefined && p.first !== null && t.kind !== "error") out.lost.add(p.first);
    const area = sheet === undefined ? null : areaOf(t, sheet);
    if (sheet === undefined || area === null) return;
    const key = sheet.name.toLowerCase();
    out.cells.set(key, [...(out.cells.get(key) ?? []), area]);
  };
  for (const text of formulas) {
    const read = tokenizeFormula(text);
    if (!read.ok) continue;
    for (const k of read.tokens.list) {
      if (k.kind !== "ref" || k.prefix?.book == null || !isIt(k.prefix.book)) continue;
      if (k.target.kind !== "name") {
        take(k.prefix, k.target);
        continue;
      }
      const name = k.target.name.toLowerCase();
      out.names.add(name);
      const own = tokenizeFormula(other.names.find((n) => n.scope === null && n.name.toLowerCase() === name)?.formula ?? "");
      for (const r of own.ok ? own.tokens.list : []) if (r.kind === "ref" && r.prefix !== null && r.prefix.book === null) take(r.prefix, r.target);
    }
  }
  return out;
}

function cellXml(at: string, v: CellValue): string {
  const x = valueXml(v);
  return `<cell r="${at}"${x.t === null ? "" : ` t="${x.t}"`}><v>${x.v}</v></cell>`;
}

/** The lists of an <externalBook>, in the order the format has them. */
function listsOf({ model }: OtherBook, reads: Reads): string {
  const sheets = model.sheets.map((s) => `<sheetName val="${quoted(s.name)}"/>`).join("");
  const names = model.names.filter((n) => n.scope === null && reads.names.has(n.name.toLowerCase())).map((n) => `<definedName name="${quoted(n.name)}" refersTo="=${quoted(n.formula)}"/>`);
  const data = model.sheets.map((s, k) => {
    const areas = reads.cells.get(s.name.toLowerCase()) ?? [];
    const by = new Map<number, Map<number, string>>();
    const put = (row: number, col: number, text: string): void => void by.set(row, (by.get(row) ?? new Map<number, string>()).set(col, text));
    if (areas.length > 0)
      for (const row of s.cells.rowNumbers()) {
        const on = areas.filter((a) => a.top <= row && row <= a.bottom);
        if (on.length > 0) for (const c of s.cells.row(row)) if (c.cached !== null && on.some((a) => a.left <= c.at.col && c.at.col <= a.right)) put(row, c.at.col, cellXml(`${columnLetters(c.at.col)}${row}`, c.cached));
      }
    // Where nothing stands in what is read, one empty cell of it says so.
    for (const a of areas) if (![...by].some(([row, cells]) => row >= a.top && row <= a.bottom && [...cells.keys()].some((col) => col >= a.left && col <= a.right))) put(a.top, a.left, `<cell r="${columnLetters(a.left)}${a.top}"/>`);
    const rows = [...by].sort(([a], [b]) => a - b).map(([row, cells]) => `<row r="${row}">${[...cells].sort(([a], [b]) => a - b).map(([, text]) => text).join("")}</row>`);
    return `<sheetData sheetId="${k}"${rows.length === 0 ? "/>" : `>${rows.join("")}</sheetData>`}`;
  });
  return `<sheetNames>${sheets}</sheetNames>${names.length === 0 ? "" : `<definedNames>${names.join("")}</definedNames>`}<sheetDataSet>${data.join("")}</sheetDataSet>`;
}

const LISTS: ReadonlySet<string> = new Set(["sheetNames", "definedNames", "sheetDataSet"]);

function anew(doc: OpenDocument, link: LinkedBook, other: OtherBook, reads: Reads): PartEdit[] {
  const read = partXml(doc, link.part);
  if (read?.ok !== true) return [];
  const t = read.xml.tokens;
  const book = childElements(t, t.root).find((k) => localName(tagName(t, k)) === "externalBook");
  if (book === undefined) return [];
  const all = childElements(t, book);
  const old = all.filter((k) => LISTS.has(localName(tagName(t, k))));
  // A part whose elements go by a prefix has the lists in the format's namespace said anew.
  const p = tagName(t, book).slice(0, -"externalBook".length);
  const lists = p === "" ? listsOf(other, reads) : listsOf(other, reads).replaceAll(/<(\/?)(\w)/gu, `<$1${p}$2`);
  const range = elementRange(t, book);
  const head = t.source.slice(range.from, t.source.indexOf(">", range.from) + 1);
  if (head.endsWith("/>")) return [{ part: link.part, text: spliceXml(t.source, [{ from: range.from, to: range.to, text: `${head.slice(0, -2)}>${lists}</${p}externalBook>` }]) }];
  const at = old[0] === undefined ? (all.at(-1) === undefined ? range.from + head.length : elementRange(t, all.at(-1) ?? 0).to) : elementRange(t, old[0]).from;
  const splices: XmlSplice[] = [{ from: at, to: at, text: lists }, ...old.map((k) => ({ ...elementRange(t, k), text: "" }))];
  return [{ part: link.part, text: spliceXml(t.source, splices) }];
}

/** The elements of a workbook part that may stand before the list of its links. */
const BEFORE: ReadonlySet<string> = new Set(["fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups", "AlternateContent", "revisionPtr"]);

/** The edits that give the workbook a link to each of these, [n + 1] the first where it has n. */
function added(doc: OpenDocument, model: WorkbookModel, others: readonly { readonly other: OtherBook; readonly reads: Reads }[]): PartEdit[] {
  const taken = new Set(model.links.map((l) => l.part.toLowerCase()));
  let n = 0;
  const fresh = others.map(({ other, reads }, k) => {
    do n++;
    while (taken.has(`/xl/externallinks/externallink${n}.xml`));
    const name = `/xl/externalLinks/externalLink${n}.xml` as PartName;
    const text = `${XML_DECLARATION}<externalLink xmlns="${MAIN}"><externalBook xmlns:r="${REL}" r:id="rId1">${listsOf(other, reads)}</externalBook></externalLink>`;
    return { name, id: `rIdLink${model.links.length + k + 1}`, edits: [{ part: name, text }, relationshipsEdit(doc, name, [{ id: "rId1", type: `${REL}/externalLinkPath`, url: encodeURI(other.file) }]).edit] };
  });
  const main = partXml(doc, model.part);
  if (main?.ok !== true) return [];
  const t = main.xml.tokens;
  const all = childElements(t, t.root);
  const list = all.find((k) => localName(tagName(t, k)) === "externalReferences");
  const p = tagName(t, t.root).slice(0, -"workbook".length);
  const refs = fresh.map((f) => `<${p}externalReference xmlns:r="${REL}" r:id="${f.id}"/>`).join("");
  const last = all.findLast((k) => BEFORE.has(localName(tagName(t, k))));
  const at = list === undefined ? (last === undefined ? 0 : elementRange(t, last).to) : elementRange(t, list).to - `</${p}externalReferences>`.length;
  const text = spliceXml(t.source, [{ from: at, to: at, text: list === undefined ? `<${p}externalReferences>${refs}</${p}externalReferences>` : refs }]);
  return [...fresh.flatMap((f) => f.edits), { part: model.part, text }, ...registryEdits(doc, [{ source: model.part, fresh: fresh.map(({ name, id }) => ({ name, id, rel: `${REL}/externalLink`, type: TYPE })) }]).edits];
}

export interface Linked {
  readonly edits: readonly PartEdit[];
  /** Sheets that formulas read and the workbook handed in has not. */
  readonly lost: readonly { readonly file: string; readonly sheet: string }[];
  /** Workbooks handed in that no formula reads. */
  readonly unread: readonly string[];
}

/** The edits that have a workbook remember `others` as they are now; `formulas`: every formula it holds or is to hold. */
export function linkEdits(doc: OpenDocument, model: WorkbookModel, others: readonly OtherBook[], formulas: readonly string[]): Linked {
  const by = (file: string) => (book: string, n: number | null): boolean => book.slice(1, -1).toLowerCase() === file.toLowerCase() || (n !== null && book === `[${n}]`);
  const out: PartEdit[] = [];
  const [lost, unread]: [Linked["lost"][number][], string[]] = [[], []];
  const more: { other: OtherBook; reads: Reads }[] = [];
  for (const other of others) {
    const k = model.links.findIndex((l) => l.target !== null && fileName(l.target).toLowerCase() === other.file.toLowerCase());
    const [link, is] = [model.links[k], by(other.file)];
    const reads = readsOf(formulas, (book) => is(book, k < 0 ? null : k + 1), other.model);
    lost.push(...[...reads.lost].map((sheet) => ({ file: other.file, sheet })));
    const isRead = reads.cells.size + reads.names.size + reads.lost.size > 0;
    if (link !== undefined) out.push(...anew(doc, link, other, reads));
    else if (isRead) more.push({ other, reads });
    if (!isRead) unread.push(other.file);
  }
  return { edits: more.length === 0 ? out : [...out, ...added(doc, model, more)], lost, unread };
}
