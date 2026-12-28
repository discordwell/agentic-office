// A cut of a file that nobody has opened. To open a contract of hundreds of pages is to split and read thousands of
// paragraphs, and a cut needs few: its lines and those round them, the section breaks, and of the rest the marks alone
// that number a note or part a range or a field that runs over a line. So the body is searched as text for these, a thin
// file of them is opened in its place and cut as any, and lists are counted by what the paragraphs before say of theirs.
// Where the text holds what this does not read so, there is no thin file, and the whole one is to be opened.
import type { OpenDocument, OpenLimits } from "@agentic-office/contracts";
import { atOnce, type Steps } from "@agentic-office/contracts/turns";
import type { PartName } from "@agentic-office/types";
import { contentTypeOf, parseContentTypes } from "../opc/content-types.ts";
import { CONTENT_TYPES_PART, openPackage } from "../opc/index.ts";
import { model } from "../opc/package.ts";
import { entryBytes } from "../opc/inflate.ts";
import { kindOfMain } from "../opc/kind.ts";
import { partKey, partNameOf } from "../opc/part-name.ts";
import { decodePart, readPart } from "../opc/xml-part.ts";
import { readZip, type ZipEntry } from "../opc/zip-read.ts";
import { listOf, numberingOf } from "../projection/describe.ts";
import { viewOf, viewSteps, type CountedItem } from "../projection/index.ts";
import { ListCounter } from "../styles/index.ts";
import { workMeter } from "../xml/meter.ts";
import type { WBlock, WPara } from "../wml/index.ts";
import { askedAt, type Asked, type AskedBy } from "./asked.ts";
import { cutSteps, type CutOutcome } from "./cut.ts";
import type { Along } from "./reached.ts";
import { paragraphsBefore } from "./units.ts";

const MAIN = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
/** So many paragraphs round a line are read whole: a cut keeps note of some, and what is struck beside a line goes with it. */
const ROUND = 10;
const STRUCK = /<w:(?:del|moveFrom|cellDel) /u;

/** A block of the body: a paragraph, a table or a control that stands in no other, as a range of the text. */
interface Stretch {
  readonly from: number;
  to: number;
  /** The number of its first paragraph, and how many it has. */
  readonly first: number;
  count: number;
}

/** The tags whose places are asked for, beside those of blocks. */
const MARKS = "bookmarkStart|bookmarkEnd|commentRangeStart|commentRangeEnd|commentReference|moveFromRangeStart|moveFromRangeEnd|moveToRangeStart|moveToRangeEnd|permStart|permEnd|fldChar|footnoteReference|endnoteReference|del|moveFrom|cellDel|sectPr";

/** Where the paragraphs, blocks and marks of the body stand in its text. */
class Body {
  readonly s: string;
  readonly blocks: Stretch[] = [];
  /** By number: where each paragraph starts; and whether it stands in a text box, which no list counts. */
  readonly starts: number[] = [];
  readonly boxed: boolean[] = [];
  /** The text boxes' ranges, whose fields are their own. */
  readonly boxes: (readonly [number, number])[] = [];
  readonly from: number;
  readonly to: number;
  private readonly marks = new Map<string, number[]>();

  constructor(s: string) {
    this.s = s;
    this.from = s.indexOf("<w:body>") + "<w:body>".length;
    this.to = s.lastIndexOf("</w:body>");
    const tag = new RegExp(`<(?:(/?)w:(p|tbl|sdt|txbxContent|${MARKS})(?=[ >/])|!)`, "gu");
    tag.lastIndex = this.from;
    let depth = 0;
    const box: number[] = [];
    let block: Stretch | null = null;
    let sound = true;
    for (let m = tag.exec(s); m !== null && m.index < this.to; m = tag.exec(s)) {
      const [opens, name] = [m[1] === "", m[2]];
      // What stands in a comment or as plain characters is no markup.
      if (name === undefined) {
        sound = false;
        break;
      }
      if (name !== "p" && name !== "tbl" && name !== "sdt" && name !== "txbxContent") {
        const had = this.marks.get(name);
        if (!opens) continue;
        if (had === undefined) this.marks.set(name, [m.index]);
        else had.push(m.index);
        continue;
      }
      const end = s.indexOf(">", m.index) + 1;
      if (name === "txbxContent") {
        if (opens) box.push(m.index);
        else {
          const from = box.pop();
          if (from !== undefined && box.length === 0) this.boxes.push([from, end]);
        }
        continue;
      }
      if (opens) {
        if (depth === 0) this.blocks.push((block = { from: m.index, to: end, first: this.starts.length, count: 0 }));
        if (name === "p") {
          this.starts.push(m.index);
          this.boxed.push(box.length > 0);
          if (block !== null) block.count++;
        }
        if (s.charCodeAt(end - 2) !== 0x2f) depth++;
      } else if (--depth === 0 && block !== null) block.to = end;
    }
    this.sound = sound && depth === 0 && box.length === 0;
  }
  /** Whether all of it is read as it is meant. */
  readonly sound: boolean;

  /** The block a place is in, by its number; -1 between two. */
  blockAt(at: number): number {
    const k = lastTo(this.blocks.length, (i) => (this.blocks[i]?.from ?? 0) <= at);
    return k >= 0 && at < (this.blocks[k]?.to ?? 0) ? k : -1;
  }
  /** The block that holds a paragraph, by both numbers. */
  blockOf(paragraph: number): number {
    return lastTo(this.blocks.length, (i) => (this.blocks[i]?.first ?? 0) <= paragraph);
  }
  text(k: number): string {
    const b = this.blocks[k];
    return b === undefined ? "" : this.s.slice(b.from, b.to);
  }
  /** Where the tags of a name stand, in their order. */
  places(name: string): readonly number[] {
    return this.marks.get(name) ?? [];
  }
  /** Every place of a text in the body. */
  *found(text: string): Generator<number> {
    for (let i = this.s.indexOf(text, this.from); i >= 0 && i < this.to; i = this.s.indexOf(text, i + text.length)) yield i;
  }
}

/** The last of so many, in order, that holds; -1 for none. */
function lastTo(count: number, holds: (i: number) => boolean): number {
  let [lo, hi] = [0, count];
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (holds(mid)) lo = mid + 1;
    else hi = mid;
  }
  return lo - 1;
}

const tagAt = (s: string, at: number): string => s.slice(at, s.indexOf(">", at) + 1);
/** The value of an attribute, however the program writes it. */
const attributeOf = (tag: string, name: string): string | undefined => new RegExp(`\\s${name}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, "u").exec(tag)?.slice(1).find((x) => x !== undefined);
const idOf = (tag: string): string => attributeOf(tag, "w:id") ?? "";
/** Whether a part writes its attributes as nearly every program does, so that they are found as text. */
const isPlain = (part: string): boolean => !/\s=|=[\s']/u.test(part);

/** What the thin body has in the place of the whole one's: pieces of text at their places, some of them whole blocks. */
class Thin {
  private readonly whole = new Set<number>();
  private readonly marks = new Map<number, string>();
  private readonly body: Body;

  constructor(body: Body) {
    this.body = body;
  }

  keep(block: number): void {
    if (block >= 0 && block < this.body.blocks.length) this.whole.add(block);
  }
  has(at: number): boolean {
    const k = this.body.blockAt(at);
    return k < 0 || this.whole.has(k);
  }
  hasBlock(k: number): boolean {
    return this.whole.has(k);
  }
  /** Markup that stands at a place in a block left out, in a paragraph of its own. */
  mark(at: number, xml: string): void {
    if (!this.has(at)) this.marks.set(at, xml);
  }
  get kept(): readonly number[] {
    return [...this.whole].sort((a, b) => a - b);
  }

  /** The text of the part, and the number in the whole body of each paragraph it has. */
  text(): { readonly xml: string; readonly numbers: readonly number[] } {
    const { s, blocks, from, to } = this.body;
    const out = [s.slice(0, from)];
    const numbers: number[] = [];
    const marks = [...this.marks].sort((a, b) => a[0] - b[0]);
    let [at, k] = [from, 0];
    blocks.forEach((b, i) => {
      out.push(s.slice(at, b.from));
      at = b.to;
      if (this.whole.has(i)) {
        out.push(s.slice(b.from, b.to));
        for (let n = 0; n < b.count; n++) numbers.push(b.first + n);
        return;
      }
      for (; k < marks.length && (marks[k]?.[0] ?? 0) < b.to; k++) {
        out.push(`<w:p>${marks[k]?.[1]}</w:p>`);
        numbers.push(b.first);
      }
    });
    out.push(s.slice(at, to), s.slice(to));
    return { xml: out.join(""), numbers };
  }
}

const RANGES = ["bookmark", "commentRange", "moveFromRange", "moveToRange", "perm"];

/** The ranges that a line stands in, or that begin or end in what is kept: both their marks. */
function ranges(body: Body, thin: Thin, lines: readonly Stretch[]): void {
  const { s } = body;
  const over = (from: number, to: number): boolean => {
    const [first, last] = [lines.findIndex((b) => b.to > from), lines.findLastIndex((b) => b.from < to)];
    return first >= 0 && last >= first;
  };
  for (const kind of RANGES) {
    const [starts, ends] = ["Start", "End"].map((half) => {
      const out = new Map<string, { readonly at: number; kept: boolean }>();
      for (const at of body.places(`${kind}${half}`)) {
        const id = idOf(tagAt(s, at));
        const had = out.get(id);
        if (had === undefined) out.set(id, { at, kept: thin.has(at) });
        else had.kept ||= thin.has(at);
      }
      return out;
    });
    for (const [id, start] of starts ?? []) {
      const end = ends?.get(id);
      if (end === undefined || !(start.kept || end.kept || over(start.at, end.at))) continue;
      for (const { at } of [start, end]) thin.mark(at, tagAt(s, at));
      if (kind !== "commentRange") continue;
      const mark = body.places("commentReference").find((at) => idOf(tagAt(s, at)) === id);
      if (mark === undefined) continue;
      const run = Math.max(s.lastIndexOf("<w:r>", mark), s.lastIndexOf("<w:r ", mark));
      thin.mark(run, s.slice(run, s.indexOf("</w:r>", mark) + "</w:r>".length));
    }
  }
}

/** The fields over several blocks that a line stands in, or that begin or end in what is kept: their marks and instructions. False: one that is not read so. */
function fields(body: Body, thin: Thin, lines: readonly Stretch[]): boolean {
  const { s } = body;
  const open: { readonly begin: number; separate: number }[] = [];
  let [box, sound] = [0, true];
  const run = (at: number, xml: string): void => thin.mark(at, `<w:r>${xml}</w:r>`);
  for (const at of body.places("fldChar")) {
    while (box < body.boxes.length && (body.boxes[box]?.[1] ?? 0) <= at) box++;
    if ((body.boxes[box]?.[0] ?? Number.POSITIVE_INFINITY) < at) continue;
    const type = attributeOf(tagAt(s, at), "w:fldCharType");
    const last = open.at(-1);
    if (type === "begin") open.push({ begin: at, separate: -1 });
    else if (last === undefined) sound &&= !thin.has(at);
    else if (type === "separate" && last.separate < 0) last.separate = at;
    else if (type === "end") {
      open.pop();
      const { begin, separate } = last;
      const [from, to] = [body.blockAt(begin), body.blockAt(at)];
      if (from === to) continue;
      const parts = [begin, separate, at].filter((x) => x >= 0);
      if (!parts.some((x) => thin.has(x)) && !lines.some((b) => begin < b.to && b.from < at)) continue;
      // One whose halves stand in a table or a control is read with all of it.
      if ([from, to].some((k) => k < 0 || body.blocks[k]?.count !== 1 || !/^<w:p[ >]/u.test(body.text(k).slice(0, 5)))) sound = false;
      run(begin, '<w:fldChar w:fldCharType="begin"/>');
      for (let i = s.indexOf("<w:instrText", begin); i >= 0 && i < (separate < 0 ? at : separate); i = s.indexOf("<w:instrText", i + 1)) run(i, s.slice(i, s.indexOf("</w:instrText>", i) + "</w:instrText>".length));
      if (separate >= 0) run(separate, '<w:fldChar w:fldCharType="separate"/>');
      run(at, '<w:fldChar w:fldCharType="end"/>');
    }
  }
  return sound && open.every((f) => !thin.has(f.begin));
}

const SETTING = /<(?:w:(pStyle|ilvl|numId)\s+w:val\s*=\s*["']([^"']*)["']|w:(numPr)>|w:(pPrChange)\s|\/w:(pPr)>)/gu;
const PROPERTIES = /\s*<w:pPr>/uy;
type Says = Pick<WPara, "styleId" | "numPr">;
/** What a paragraph says of its style and list, by its start in the text. */
function saysOf(s: string, start: number): Says {
  const inner = s.indexOf(">", start) + 1;
  PROPERTIES.lastIndex = inner;
  if (s.charCodeAt(inner - 2) === 0x2f || !PROPERTIES.test(s)) return { styleId: null, numPr: null };
  let styleId: string | null = null;
  let numPr: { ilvl: number | null; numId: number | null } | null = null;
  SETTING.lastIndex = inner;
  for (let m = SETTING.exec(s); m !== null; m = SETTING.exec(s)) {
    const [, name, value = ""] = m;
    if (m[4] !== undefined || m[5] !== undefined) break;
    if (m[3] !== undefined) numPr ??= { ilvl: null, numId: null };
    else if (name === "pStyle") styleId ??= value;
    else if (numPr !== null && name === "ilvl") numPr.ilvl ??= Number(value);
    else if (numPr !== null && name === "numId") numPr.numId ??= Number(value);
  }
  return { styleId, numPr };
}

const parasIn = (blocks: readonly WBlock[]): WPara[] => blocks.flatMap((b) => (b.k === "p" ? [b] : b.k === "sdt" ? parasIn(b.blocks) : b.rows.flatMap((r) => r.cells.flatMap((c) => parasIn(c.blocks)))));

/** What each paragraph of the thin body counts in its list, by its element, with all that stand before it in the whole one. */
function counted(doc: OpenDocument, body: Body, thin: Thin, says: readonly Says[]): Map<number, CountedItem> | null {
  const view = viewOf(doc);
  const { wdoc } = view;
  const story = wdoc.stories.find((x) => x.scope === "body");
  const own = view.stories.find((x) => x.scope === "body")?.counted;
  const out = new Map<number, CountedItem>();
  if (story === undefined || own === undefined) return null;
  const counter = new ListCounter(wdoc.numbering, wdoc.sheet);
  const kept = parasIn(story.blocks);
  const [before, byNumber] = [paragraphsBefore(story.named), new Map<number, WPara>()];
  const { numbers } = thin.text();
  for (const p of kept) byNumber.set(numbers[before[p.at] ?? -1] ?? -1, p);
  const lists = new Map<string, ReturnType<typeof numberingOf>>();
  for (const [k, b] of body.blocks.entries()) {
    if (b.first >= says.length) break;
    if (thin.hasBlock(k)) {
      for (let i = b.first; i < b.first + b.count; i++) {
        const p = byNumber.get(i);
        if (p === undefined || !own.has(p.at)) continue;
        const item = listOf(wdoc, counter, p, p.styleId ?? wdoc.sheet.defaultParagraph);
        if (item !== null) out.set(p.at, item);
      }
      continue;
    }
    for (let i = b.first; i < b.first + b.count; i++) {
      const p = says[i];
      if (p === undefined || body.boxed[i] === true) continue;
      const key = `${p.styleId ?? ""}|${p.numPr?.numId ?? ""}|${p.numPr?.ilvl ?? ""}|${p.numPr === null}`;
      const list = lists.has(key) ? lists.get(key) : numberingOf(wdoc, p as WPara, p.styleId ?? wdoc.sheet.defaultParagraph);
      lists.set(key, list ?? null);
      if (list) counter.next(list.numId, list.ilvl, null);
    }
  }
  return out;
}

/** The blocks left out before the last line that an item of a list is struck in, or whose list says of a decision: these are read whole. */
function struck(body: Body, thin: Thin, last: number): void {
  for (const tag of ["del", "moveFrom", "cellDel", "sectPr"])
    for (const at of body.places(tag)) {
      const k = body.blockAt(at);
      if ((body.blocks[k]?.first ?? Number.POSITIVE_INFINITY) <= last || tag === "sectPr") thin.keep(k);
    }
}

/** The styles part with those styles alone that something kept may name, and those these rest on. */
function thinStyles(sheet: string, texts: readonly string[], used: ReadonlySet<string>): string {
  if (!isPlain(sheet)) return sheet;
  const all = new Map<string, { readonly from: number; readonly to: number }>();
  const tag = /<w:style [^>]*>/gu;
  const first: string[] = [];
  for (let m = tag.exec(sheet); m !== null; m = tag.exec(sheet)) {
    const end = sheet.indexOf("</w:style>", m.index);
    if (end < 0 || m[0].endsWith("/>")) return sheet;
    const id = /\sw:styleId="([^"]*)"/u.exec(m[0])?.[1] ?? "";
    if (!all.has(id)) all.set(id, { from: m.index, to: end + "</w:style>".length });
    else return sheet;
    if (/\sw:default="(?:1|true|on)"/u.test(m[0])) first.push(id);
    tag.lastIndex = end;
  }
  const reached = new Set<string>();
  const reach = (id: string): void => {
    const at = all.get(id);
    if (at === undefined || reached.has(id)) return;
    reached.add(id);
    for (const [, name = ""] of sheet.slice(at.from, at.to).matchAll(/<w:(?:basedOn|link|next|pStyle|rStyle|tblStyle) w:val="([^"]*)"/gu)) reach(name);
  };
  for (const id of [...first, ...used]) reach(id);
  for (const text of texts) for (const [, id = ""] of text.matchAll(/<w:(?:[pr]Style|tblStyle|styleLink|numStyleLink|defaultTableStyle|clickAndTypeStyle)\s+w:val="([^"]*)"/gu)) reach(id);
  let [out, at] = ["", 0];
  for (const [id, { from, to }] of all) {
    if (reached.has(id)) continue;
    out += sheet.slice(at, from);
    at = to;
  }
  return out + sheet.slice(at);
}

/**
 * The numbering part with the lists alone that something kept may name, and their definitions. The last number of each
 * kind stays, since a new list of the cut takes the next one.
 */
function thinLists(part: string, texts: readonly string[], used: ReadonlySet<number>): string {
  if (!isPlain(part)) return part;
  const [nums, abstracts] = ["num", "abstractNum"].map((name) => {
    const out = new Map<number, { readonly from: number; readonly to: number; readonly xml: string }>();
    const tag = new RegExp(`<w:${name} [^>]*w:${name === "num" ? "numId" : "abstractNumId"}="(\\d+)"[^>]*>`, "gu");
    for (let m = tag.exec(part); m !== null; m = tag.exec(part)) {
      const to = part.indexOf(`</w:${name}>`, m.index) + `</w:${name}>`.length;
      if (m[0].endsWith("/>") || to <= m.index || out.has(Number(m[1]))) return null;
      out.set(Number(m[1]), { from: m.index, to, xml: part.slice(m.index, to) });
      tag.lastIndex = to;
    }
    return out;
  });
  if (!nums || !abstracts || nums.size === 0) return part;
  const lists = new Set([...used, Math.max(...nums.keys())]);
  for (const text of texts) for (const [, id = ""] of text.matchAll(/<w:numId\s+w:val="(\d+)"/gu)) lists.add(Number(id));
  const definitions = new Set([Math.max(...abstracts.keys())]);
  for (const id of lists) definitions.add(Number(/<w:abstractNumId\s+w:val="(\d+)"/u.exec(nums.get(id)?.xml ?? "")?.[1] ?? -1));
  // One that takes its levels from a style's, or gives a style them, is found by that style.
  for (const [id, { xml }] of abstracts) if (/<w:(?:styleLink|numStyleLink)[\s>]/u.test(xml)) definitions.add(id);
  const gone = [...[...nums].filter(([id]) => !lists.has(id)), ...[...abstracts].filter(([id]) => !definitions.has(id))].map(([, x]) => x).sort((a, b) => a.from - b.from);
  let [out, at] = ["", 0];
  for (const { from, to } of gone) {
    out += part.slice(at, from);
    at = to;
  }
  return out + part.slice(at);
}

/** Which paragraph of the body each line asked for shows, by its number; null for one that is not told so. */
function numbersAsked(body: Body, asked: readonly AskedBy[]): number[] | null {
  const out: number[] = [];
  for (const by of asked) {
    if ("at" in by) {
      if (by.at >= body.starts.length) return null;
      out.push(by.at);
      continue;
    }
    if (!/^[0-9A-Fa-f]{8}$/u.test(by.para)) return null;
    const at = [...new Set([by.para, by.para.toUpperCase(), by.para.toLowerCase()])].flatMap((id) => [...body.found(` w14:paraId="${id}"`)]);
    const tag = body.s.lastIndexOf("<", at[0] ?? 0);
    if (at.length !== 1 || !/^<w:(?:p|tr) /u.test(body.s.slice(tag, tag + 6))) return null;
    // A row's first paragraph.
    out.push(lastTo(body.starts.length, (i) => (body.starts[i] ?? 0) <= tag) + (body.s.startsWith("<w:tr", tag) ? 1 : 0));
  }
  return out;
}

const latin = (bytes: Uint8Array): string => Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength).toString("latin1");

/** The file opened with other bytes for some of its parts, by the names of their entries. */
function openedThin(bytes: Uint8Array, limits: OpenLimits, parts: ReadonlyMap<string, Uint8Array>): OpenDocument | null {
  const meter = workMeter();
  const opened = openPackage(bytes, limits, ["wordprocessing"], meter, (e, contentType) => {
    const own = parts.get(e.name);
    const part = own === undefined ? null : decodePart(partNameOf(e.name), own, meter);
    return part?.ok === true ? { name: partNameOf(e.name), contentType, xml: part.xml } : null;
  });
  if (!opened.ok) return null;
  const m = model(opened.doc);
  // A part that a cut leaves as it is here is not the one that lies packed in the file.
  const slots = m.slots.map((x) => ({ ...x, data: parts.get(x.entry?.name ?? "") ?? x.data }));
  return { ...m, slots } as unknown as OpenDocument;
}

/** A cut of these lines of a file's bytes, the same as of the file opened; null where the file is to be opened for it. */
export const cutThin = (bytes: Uint8Array, limits: OpenLimits, asked: readonly AskedBy[], along?: Along): CutOutcome | null => atOnce(thinSteps(bytes, limits, asked, along));

/** As cutThin, in steps. */
export function* thinSteps(bytes: Uint8Array, limits: OpenLimits, asked: readonly AskedBy[], along: Along = {}): Steps<CutOutcome | null> {
  const meter = workMeter();
  const zip = readZip(bytes, limits, meter);
  if (!zip.ok) return null;
  const { entries } = zip.archive;
  const read = (e: ZipEntry | undefined): string | null => {
    const r = e === undefined ? null : entryBytes(e, limits, meter);
    return r?.ok === true ? latin(r.bytes) : null;
  };
  const listed = entries.find((e) => partKey(e.name) === partKey(CONTENT_TYPES_PART));
  const typed = listed === undefined ? null : entryBytes(listed, limits, meter);
  const types = typed?.ok === true ? readPart(CONTENT_TYPES_PART, typed.bytes, meter) : null;
  const known = types?.ok === true ? parseContentTypes(types.xml.tokens) : null;
  if (known?.ok !== true) return null;
  const typeOf = (e: ZipEntry): string => (e.folder ? "" : (contentTypeOf(known.types, partNameOf(e.name)) ?? "").toLowerCase());
  const [mains, sheets] = [entries.filter((e) => kindOfMain(typeOf(e)) === "wordprocessing"), entries.filter((e) => typeOf(e).endsWith("wordprocessingml.styles+xml"))];
  const [main, sheet, numbering] = [mains[0], sheets[0], entries.find((e) => typeOf(e).endsWith("wordprocessingml.numbering+xml"))];
  const s = read(main);
  if (main === undefined || s === null || mains.length > 1 || sheets.length > 1) return null;
  const root = s.slice(0, s.indexOf("<w:body>"));
  // A program that writes its attributes otherwise writes all of them so.
  if (!root.includes(MAIN) || !/^(?:\u00EF\u00BB\u00BF)?(?:<\?xml [^>]*encoding=["']utf-8["'][^>]*\?>\s*)?<w:document\s[^']*$/iu.test(root)) return null;
  const name = partNameOf(main.name);
  const inBody = asked.filter((a) => a.part === undefined || partKey(a.part) === partKey(name));
  // The notes come with the lines their marks are on, which only their own part tells.
  if (inBody.length === 0 || asked.some((a) => a.part !== undefined && /(?:foot|end)notes\.xml$/iu.test(a.part))) return null;

  yield;
  const body = new Body(s);
  yield;
  if (!body.sound || body.to < 0) return null;
  const numbers = numbersAsked(body, inBody);
  if (numbers === null) return null;
  const thin = new Thin(body);
  const mine = [...new Set(numbers.map((n) => body.blockOf(n)))].sort((a, b) => a - b);
  const isLine = (k: number): boolean => /^<w:p[ >/]/u.test(s.slice(body.blocks[k]?.from ?? 0, (body.blocks[k]?.from ?? 0) + 5));
  const beside = along.beside === true ? [(mine[0] ?? 0) - 1, (mine.at(-1) ?? 0) + 1].filter((k) => k >= 0 && k < body.blocks.length && isLine(k)) : [];
  const lines = [...new Set([...mine, ...beside])].sort((a, b) => a - b).flatMap((k) => body.blocks[k] ?? []);
  for (const b of lines) for (let n = b.first - ROUND; n < b.first + b.count + ROUND; n++) if (n >= 0 && n < body.starts.length) thin.keep(body.blockOf(n));
  const last = Math.max(...lines.map((b) => b.first + b.count - 1));
  struck(body, thin, last);
  // Of a line's neighbours one at least is not struck, or there are none further on.
  for (const b of lines)
    for (const by of [-1, 1]) {
      let k = body.blockOf(b.first) + by;
      while (thin.hasBlock(k) && STRUCK.test(body.text(k))) k += by;
      if (k >= 0 && k < body.blocks.length && !thin.hasBlock(k)) return null;
    }
  if (lines.some((b) => /<w:(?:foot|end)noteReference /u.test(s.slice(b.from, b.to))))
    for (const tag of ["footnoteReference", "endnoteReference"]) for (const at of body.places(tag)) thin.mark(at, `<w:r>${tagAt(s, at)}</w:r>`);
  yield;
  ranges(body, thin, lines);
  if (!fields(body, thin, lines)) return null;
  const { xml, numbers: at } = thin.text();
  if (xml.includes("<mc:AlternateContent") && body.blocks.some((b, k) => s.slice(k === 0 ? body.from : (body.blocks[k - 1]?.to ?? 0), b.from).includes("<mc:AlternateContent"))) return null;

  const texts = entries.filter((e) => /wordprocessingml\.(?:header|footer|footnotes|endnotes|comments|settings)\+xml$/u.test(typeOf(e))).map((e) => read(e) ?? "");
  yield;
  const says = body.starts.slice(0, last + 1).map((start) => saysOf(s, start));
  yield;
  // A part that is thin nowhere stays as it lies packed, as it does in a cut of the file opened.
  const thinned = new Map<string, Uint8Array>();
  const thinner = (e: ZipEntry, was: string, now: string): void => void (was === now ? null : thinned.set(e.name, Buffer.from(now, "latin1")));
  thinner(main, s, xml);
  const [styles, lists] = [read(sheet), read(numbering)];
  // Which styles have the names asked for says the whole sheet.
  const sheetNow = styles === null ? "" : along.styles !== undefined && along.styles.length > 0 ? styles : thinStyles(styles, [xml, ...texts, lists ?? ""], new Set(says.map((p) => p.styleId ?? "")));
  if (sheet !== undefined && styles !== null) thinner(sheet, styles, sheetNow);
  if (numbering !== undefined && lists !== null) thinner(numbering, lists, thinLists(lists, [xml, ...texts, sheetNow], new Set(says.flatMap((p) => p.numPr?.numId ?? []))));
  yield;
  const doc = openedThin(bytes, limits, thinned);
  yield;
  if (doc === null) return null;
  const back = new Map(at.map((n, k) => [n, k] as const));
  const some: Asked[] = [];
  for (const by of asked) {
    const own = "at" in by && inBody.includes(by) ? { part: by.part, at: back.get(by.at) ?? -1 } : by;
    const there = askedAt(doc, own);
    if (there?.length !== 1) return null;
    some.push(...there);
  }
  yield* viewSteps(doc);
  const counts = counted(doc, body, thin, says);
  yield;
  const made = counts === null ? null : yield* cutSteps(doc, some, along, counts);
  yield;
  if (made?.ok !== true) return null;
  const own = (part: PartName): boolean => partKey(part) === partKey(name);
  // An id that stands a second time elsewhere in the body names no paragraph for good.
  const ids = made.beside.flatMap((b) => (own(b.part) ? (b.para ?? []) : []));
  const twice = new Set<string>();
  if (ids.length > 0) {
    const seen = new Set<string>();
    for (const [, id = ""] of s.matchAll(new RegExp(` w14:paraId="(${ids.join("|")})"`, "gu"))) (seen.has(id) ? twice : seen).add(id);
  }
  return {
    ...made,
    places: made.places.map((p) => (own(p.part) ? { ...p, at: at[p.at] ?? p.at } : p)),
    beside: made.beside.map((b) => (own(b.part) ? { ...b, at: at[b.at] ?? b.at, para: b.para !== null && !twice.has(b.para) ? b.para : null } : b)),
  };
}
