// The core's own cross-reference reader: sections found by the /Prev chain walked back from the last startxref,
// never by splitting the bytes at %%EOF, a hybrid table's /XRefStm followed. Which entry is current for each object
// comes from the chain, and doc.ts reads each object where that entry places it.
import { inflate, unpredict } from "./inflate.ts";
import { revisionsOf, type RevisionSpan } from "./revisions.ts";
import { Cursor, latin1Bytes, lastIndexOf, readIndirect, readValue } from "./syntax.ts";
import { arrayOf, dictOf, nameOf, numOf, type PdfDict, type PdfValue, objRef } from "./value.ts";

/** hybrid: a table whose trailer names an /XRefStm; objects in object streams are listed only there. */
export type XrefForm = "table" | "stream" | "hybrid";
export type XrefEntry =
  | { readonly kind: "n"; readonly at: number; readonly gen: number }
  | { readonly kind: "c"; readonly stream: number; readonly index: number }
  | { readonly kind: "f"; readonly gen: number };
export type LiveEntry = Exclude<XrefEntry, { kind: "f" }>;
export interface XrefSection {
  /** The table's "xref" keyword, or the cross-reference stream object's first byte. */
  readonly at: number;
  readonly form: XrefForm;
  /** The trailer, or the cross-reference stream's dictionary. */
  readonly trailer: PdfDict;
  /** A hybrid table's own entries with its /XRefStm's, which fill the table's free and missing ones. */
  readonly entries: ReadonlyMap<number, XrefEntry>;
  /** The cross-reference stream's object number, for a stream section or a hybrid table's /XRefStm. */
  readonly streamNum: number | null;
}
export interface XrefChain {
  /** The value of the file's last startxref. */
  readonly startxref: number;
  /** Newest first, as /Prev walks them. */
  readonly sections: readonly XrefSection[];
  /** Every object in use through the whole chain, with the index of the section that lists it. */
  readonly live: ReadonlyMap<number, { readonly entry: LiveEntry; readonly section: number }>;
  /** The newest trailer, with /Root, /Info, /ID and /Encrypt taken from an older one where it lacks them. */
  readonly trailer: PdfDict;
  readonly size: number;
  /** In file order. */
  readonly revisions: readonly RevisionSpan[];
  /** For each section, the index of its revision. */
  readonly sectionRevision: readonly number[];
  readonly linearized: boolean;
  /** True when the chain could not be walked as written: an appended section must point at a valid last one. */
  readonly repaired: boolean;
  readonly problems: readonly string[];
}

const STARTXREF = latin1Bytes("startxref");
const INHERITED_TRAILER_KEYS = ["Root", "Info", "ID", "Encrypt"];

/** Reads the chain; a file whose chain breaks gives the sections read before the break and repaired: true. */
export function readXref(bytes: Uint8Array): XrefChain {
  const problems: string[] = [];
  const at = lastIndexOf(bytes, STARTXREF);
  const start = at < 0 ? null : new Cursor(bytes, at + STARTXREF.length).integer();
  if (start === null) problems.push("the file has no startxref");
  const sections = start === null ? [] : walk(bytes, start, problems);
  const live = liveEntries(sections);
  checkOffsets(bytes, live, problems);
  const { revisions, sectionRevision } = revisionsOf(bytes, sections, problems);
  const trailer = withRoot(bytes, mergedTrailer(sections), problems);
  // A loop, not Math.max(...keys): a long printed workbook converts to more objects than a call takes arguments.
  let largest = -1;
  for (const num of live.keys()) if (num > largest) largest = num;
  return {
    startxref: start ?? 0,
    sections,
    live,
    trailer,
    size: Math.max(numOf(trailer.get("Size")) ?? 0, largest + 1),
    revisions,
    sectionRevision,
    linearized: isLinearized(bytes),
    repaired: problems.length > 0 || sections.length === 0,
    problems,
  };
}

function walk(bytes: Uint8Array, start: number, problems: string[]): XrefSection[] {
  const sections: XrefSection[] = [];
  const seen = new Set<number>();
  let next: number | null = start;
  while (next !== null) {
    if (seen.has(next)) {
      problems.push(`/Prev ${next} loops back to a section already read`);
      break;
    }
    seen.add(next);
    const section = sectionAt(bytes, next, problems);
    if (section === null) break;
    sections.push(section);
    next = numOf(section.trailer.get("Prev"));
  }
  return sections;
}

function sectionAt(bytes: Uint8Array, at: number, problems: string[]): XrefSection | null {
  if (at <= 0 || at >= bytes.length) {
    problems.push(`a section offset ${at} lies outside the file of ${bytes.length} bytes`);
    return null;
  }
  try {
    const c = new Cursor(bytes, at);
    if (c.keyword("xref")) return tableSection(bytes, c, at, problems);
    const stream = streamSection(bytes, at);
    return {
      at,
      form: "stream",
      trailer: stream.dict,
      entries: stream.entries,
      streamNum: stream.num,
    };
  } catch (error) {
    problems.push(`byte ${at} holds no readable cross-reference section: ${String(error)}`);
    return null;
  }
}

function tableSection(bytes: Uint8Array, c: Cursor, at: number, problems: string[]): XrefSection {
  const entries = new Map<number, XrefEntry>();
  for (;;) {
    const first = c.integer();
    const count = first === null ? null : c.integer();
    if (first === null || count === null) break;
    for (let i = 0; i < count; i++) {
      const offset = c.integer();
      const gen = c.integer();
      c.skip();
      const kind = c.peek();
      if (offset === null || gen === null || (kind !== 0x6e && kind !== 0x66))
        throw new Error(`entry ${first + i} of the table at ${at} is not "offset gen n|f"`);
      c.at++;
      if (!entries.has(first + i))
        entries.set(first + i, kind === 0x6e ? { kind: "n", at: offset, gen } : { kind: "f", gen });
    }
  }
  if (!c.keyword("trailer")) throw new Error(`the table at ${at} has no trailer`);
  const trailer = dictOf(readValue(c));
  if (trailer === null) throw new Error(`the trailer of the table at ${at} is not a dictionary`);
  const stm = numOf(trailer.get("XRefStm"));
  if (stm === null) return { at, form: "table", trailer, entries, streamNum: null };
  try {
    const hybrid = streamSection(bytes, stm);
    for (const [num, entry] of hybrid.entries)
      if (entries.get(num)?.kind !== "n" && entry.kind !== "f") entries.set(num, entry);
    return { at, form: "hybrid", trailer, entries, streamNum: hybrid.num };
  } catch (error) {
    problems.push(`the /XRefStm ${stm} of the table at ${at} is unreadable: ${String(error)}`);
    return { at, form: "hybrid", trailer, entries, streamNum: null };
  }
}

/** A cross-reference stream: its dictionary and entries by /W and /Index. */
function streamSection(
  bytes: Uint8Array,
  at: number,
): { readonly num: number; readonly dict: PdfDict; readonly entries: Map<number, XrefEntry> } {
  const { num, value } = readIndirect(bytes, at);
  if (value.t !== "stream" || nameOf(value.v.dict.get("Type")) !== "XRef")
    throw new Error(`object ${num} at ${at} is not a cross-reference stream`);
  const dict = value.v.dict;
  const widths = (arrayOf(dict.get("W")) ?? []).map((w) => numOf(w) ?? 0);
  const size = numOf(dict.get("Size")) ?? 0;
  const index = (
    arrayOf(dict.get("Index")) ?? [
      { t: "num", v: 0 },
      { t: "num", v: size },
    ]
  ).map((v: PdfValue) => numOf(v) ?? 0);
  const data = decodeXrefData(value.v.raw, dict);
  const entries = new Map<number, XrefEntry>();
  const row = widths.reduce((a, b) => a + b, 0);
  let pos = 0;
  for (let s = 0; s + 1 < index.length; s += 2) {
    for (let i = 0; i < (index[s + 1] ?? 0) && pos + row <= data.length; i++, pos += row) {
      const fields = readFields(data, pos, widths);
      const entry = entryOf(fields, widths[0] === 0);
      const n = (index[s] ?? 0) + i;
      if (entry !== null && !entries.has(n)) entries.set(n, entry);
    }
  }
  return { num, dict, entries };
}

function decodeXrefData(raw: Uint8Array, dict: PdfDict): Uint8Array {
  const filter = dict.get("Filter");
  const name = nameOf(filter) ?? nameOf(arrayOf(filter)?.[0]);
  if (filter === undefined) return raw;
  if (name !== "FlateDecode" || (arrayOf(filter)?.length ?? 1) > 1)
    throw new Error(`a cross-reference stream filtered by ${name ?? "an array"} is not read here`);
  const parms = dictOf(dict.get("DecodeParms") ?? arrayOf(dict.get("DecodeParms"))?.[0]);
  return unpredict(inflate(raw), parms);
}

function readFields(data: Uint8Array, pos: number, widths: readonly number[]): number[] {
  let at = pos;
  return widths.map((w) => {
    let v = 0;
    for (let k = 0; k < w; k++) v = v * 256 + (data[at++] ?? 0);
    return v;
  });
}

function entryOf(fields: readonly number[], typeOmitted: boolean): XrefEntry | null {
  const [type = 1, f2 = 0, f3 = 0] = typeOmitted ? [1, fields[1], fields[2]] : fields;
  if (type === 0) return { kind: "f", gen: f3 };
  if (type === 1) return { kind: "n", at: f2, gen: f3 };
  if (type === 2) return { kind: "c", stream: f2, index: f3 };
  return null;
}

function liveEntries(
  sections: readonly XrefSection[],
): Map<number, { readonly entry: LiveEntry; readonly section: number }> {
  const decided = new Map<number, { readonly entry: XrefEntry; readonly section: number }>();
  sections.forEach((s, section) => {
    for (const [num, entry] of s.entries)
      if (num > 0 && !decided.has(num)) decided.set(num, { entry, section });
  });
  const live = new Map<number, { readonly entry: LiveEntry; readonly section: number }>();
  for (const [num, d] of decided)
    if (d.entry.kind !== "f") live.set(num, { entry: d.entry, section: d.section });
  return live;
}

/** Every in-use entry must point at its own "n g obj" header. */
function checkOffsets(
  bytes: Uint8Array,
  live: ReadonlyMap<number, { readonly entry: LiveEntry }>,
  problems: string[],
): void {
  let bad = 0;
  for (const [num, { entry }] of live) {
    if (entry.kind === "c") {
      if (!live.has(entry.stream))
        bad += note(
          problems,
          bad,
          `object ${num} sits in object stream ${entry.stream}, which is not in use`,
        );
      continue;
    }
    const c = new Cursor(bytes, entry.at);
    if (c.integer() !== num || c.integer() !== entry.gen || !c.keyword("obj"))
      bad += note(
        problems,
        bad,
        `the entry of object ${num} points at byte ${entry.at}, which does not hold "${num} ${entry.gen} obj"`,
      );
  }
  if (bad > 3) problems.push(`${bad - 3} more entries point at the wrong bytes`);
}

function note(problems: string[], bad: number, what: string): number {
  if (bad < 3) problems.push(what);
  return 1;
}

const ROOT = /\/Root\s+(\d+)\s+(\d+)\s+R\b/gu;
const CATALOG = /(?:^|\s)(\d+)\s+(\d+)\s+obj\s*<<(?:(?!endobj)[\s\S]){0,2000}?\/Type\s*\/Catalog\b/gu;

/**
 * The trailer of a file whose cross-reference is not where the file says, or damaged, as viewers mend one: its catalog is
 * the last one that a trailer anywhere in the file names, else the last there is. An encrypted file's is not mended.
 */
function withRoot(bytes: Uint8Array, trailer: PdfDict, problems: string[]): PdfDict {
  if (trailer.has("Root") || problems.length === 0) return trailer;
  const text = new TextDecoder("latin1").decode(bytes);
  if (/\/Encrypt\s+\d+\s+\d+\s+R\b/u.test(text)) return trailer;
  const last = [...text.matchAll(ROOT)].at(-1) ?? [...text.matchAll(CATALOG)].at(-1);
  if (last === undefined) return trailer;
  return new Map(trailer).set("Root", { t: "ref", v: objRef(Number(last[1]), Number(last[2])) });
}

function mergedTrailer(sections: readonly XrefSection[]): PdfDict {
  const out = new Map(sections[0]?.trailer ?? []);
  for (const key of INHERITED_TRAILER_KEYS) {
    if (out.has(key)) continue;
    const older = sections.find((s) => s.trailer.has(key))?.trailer.get(key);
    if (older !== undefined) out.set(key, older);
  }
  return out;
}

/** True only when the first object is a linearization dictionary whose /L equals the file's length. */
function isLinearized(bytes: Uint8Array): boolean {
  const head = String.fromCharCode(...bytes.subarray(0, Math.min(bytes.length, 2048)));
  const m = /\d+\s+\d+\s+obj\b/u.exec(head);
  if (m === null) return false;
  try {
    const { value } = readIndirect(bytes, m.index);
    const dict = dictOf(value);
    return dict?.has("Linearized") === true && numOf(dict.get("L")) === bytes.length;
  } catch {
    return false;
  }
}
