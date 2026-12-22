// What stands in a Word 97 to 2003 file (.doc, [MS-DOC]): the words of its stories from its piece table, and its tables,
// pictures, notes, comments and tracked words from the properties of its paragraphs and runs.
import { compoundFile, type CompoundFile } from "../../core/opc/ole2.ts";
import { workMeter } from "../../core/xml/index.ts";
import { DocTally } from "./doc-tally.ts";
import { drawnAnew } from "./fields.ts";
import { artRecords, picturesIn } from "./office-art.ts";
import { paragraphStretches, runStretches, type Stretch } from "./sprm.ts";
import type { DocStands, OldRead, Story } from "./types.ts";

const viewOf = (b: Uint8Array): DataView => new DataView(b.buffer, b.byteOffset, b.byteLength);

/** The header of the main stream: its flags, the length of each story, and where each table of the file lies. */
interface Fib {
  readonly flags: number;
  readonly lengths: readonly number[];
  readonly table: (n: number) => DataView;
}

/** Numbers of the tables in the header's list ([MS-DOC] 2.5.6). */
const TABLE = { footnotes: 2, comments: 4, runs: 12, paragraphs: 13, pieces: 33, endnotes: 46, drawings: 50 } as const;
const ENCRYPTED = 0x0100;
const SECOND_TABLE = 0x0200;
/** The first version whose header has this form, Word 97's. */
const WORD_97 = 0x00c1;

function fibOf(main: DataView, file: CompoundFile): Fib | null {
  const flags = main.getUint16(0x0a, true);
  const tables = file.stream((flags & SECOND_TABLE) === 0 ? "0Table" : "1Table");
  if (tables === null) return null;
  const lengthsAt = 34 + 2 * main.getUint16(32, true) + 2;
  const listAt = lengthsAt + 4 * main.getUint16(lengthsAt - 2, true) + 2;
  const count = main.getUint16(listAt - 2, true);
  return {
    flags,
    lengths: Array.from({ length: 8 }, (_, k) => main.getUint32(lengthsAt + 4 * (3 + k), true)),
    table(n) {
      const [at, length] = n < count ? [main.getUint32(listAt + 8 * n, true), main.getUint32(listAt + 8 * n + 4, true)] : [0, 0];
      return viewOf(tables.subarray(at, at + length));
    },
  };
}

/** A stretch of the text as one piece of the file keeps it. */
interface Piece {
  readonly from: number;
  readonly at: number;
  readonly count: number;
  readonly wide: boolean;
}

/** The text's pieces in the order it is read. */
function piecesOf(clx: DataView): Piece[] {
  let p = 0;
  while (p + 3 <= clx.byteLength && clx.getUint8(p) === 1) p += 3 + clx.getUint16(p + 1, true);
  if (p + 5 > clx.byteLength || clx.getUint8(p) !== 2) return [];
  const count = Math.floor((clx.getUint32(p + 1, true) - 4) / 12);
  const at = p + 5;
  return Array.from({ length: count }, (_, i) => {
    const from = clx.getUint32(at + 4 * i, true);
    const kept = clx.getUint32(at + 4 * (count + 1) + 8 * i + 2, true);
    const wide = (kept & 0x40000000) === 0;
    return { from, count: clx.getUint32(at + 4 * i + 4, true) - from, at: wide ? kept : (kept & 0x3fffffff) >>> 1, wide };
  });
}

const NARROW = new TextDecoder("windows-1252");
const WIDE = new TextDecoder("utf-16le");

/** The text in whole, one character for each of its places. */
const textOf = (main: Uint8Array, pieces: readonly Piece[]): string =>
  pieces.map((p) => (p.wide ? WIDE : NARROW).decode(main.subarray(p.at, p.at + p.count * (p.wide ? 2 : 1)))).join("");

/** The places in the text that a stretch of the file's bytes holds. */
function placesOf(pieces: readonly Piece[], s: Stretch): (readonly [number, number])[] {
  return pieces.flatMap((p) => {
    const size = p.wide ? 2 : 1;
    const from = Math.max(s.from, p.at);
    const to = Math.min(s.to, p.at + p.count * size);
    return from < to ? [[p.from + (from - p.at) / size, p.from + (to - p.at) / size] as const] : [];
  });
}

const SPRM = { deleted: 0x0800, inserted: 0x0801, symbol: 0x6a09, picture: 0x6a03, data: 0x0806, object: 0x080a, inTable: 0x2416 } as const;

/** For each place of the text, whether the stretches `has` picks hold it. */
function marked(length: number, pieces: readonly Piece[], of: readonly Stretch[], has: (s: Stretch) => boolean): Uint8Array {
  const out = new Uint8Array(length);
  for (const s of of) if (has(s)) for (const [from, to] of placesOf(pieces, s)) out.fill(1, from, to);
  return out;
}

const on = (sprm: number) => (s: Stretch): boolean => (s.sprms.get(sprm) ?? 0) !== 0;

/** The main text, footnotes, headers, macros' text, comments, endnotes, text boxes, headers' text boxes, in their order. */
const STORIES: readonly (Story | null)[] = ["text", "notes", "headers", null, "comments", "notes", "text", "headers"];
const PICTURE = "\u0001";
const [FIELD, SHOWN, FIELD_END] = ["\u0013", "\u0014", "\u0015"];
const CELL = "\u0007";
const HYPHEN = "\u001e";
/** The ends of a cell, a paragraph, a line, a page and a column, and a tab. */
const GAP = /[\u0007\t-\u000e]/u;
const NO_WORD = /[\u0000-\u001f]/u;

interface Marks {
  readonly inserted: Uint8Array;
  readonly deleted: Uint8Array;
  readonly symbols: Uint8Array;
  readonly pictures: Uint8Array;
  readonly table: Uint8Array;
}

/** One story's words and things, a field's own instruction left out. */
function storyInto(tally: DocTally, text: string, from: number, to: number, story: Story, m: Marks): void {
  /** The fields the place stands in: whether what it shows has begun, is an embedded object, or is drawn anew. */
  const fields: { shown: boolean; readonly object: boolean; readonly drawn: boolean }[] = [];
  let table = false;
  let [ins, del] = [0, 0];
  const turn = (i: number, d: number): void => {
    if (i !== ins || d !== del) tally.change(i - ins, d - del);
    [ins, del] = [i, d];
  };
  for (let k = from; k < to; k++) {
    const c = text[k] ?? "";
    turn(m.inserted[k] ?? 0, m.deleted[k] ?? 0);
    // A row's own end may keep its properties elsewhere, and yet only a table holds one.
    const inTable = m.table[k] === 1 || c === CELL;
    if (inTable !== table) tally.table(inTable ? 1 : -1);
    table = inTable;
    const field = fields.at(-1);
    if (c === FIELD) {
      const asks = text.slice(k + 1, k + 20);
      const object = /^\s*EMBED\b/u.test(asks);
      if (object) tally.things.objects++;
      fields.push({ shown: false, object, drawn: drawnAnew(asks) });
    } else if (c === SHOWN && field !== undefined) field.shown = true;
    else if (c === FIELD_END) fields.pop();
    else if (GAP.test(c)) tally.gap(story);
    else if (c === PICTURE && m.pictures[k] === 1 && story !== "headers" && !fields.some((f) => f.object)) tally.things.pictures++;
    else if (c === HYPHEN) tally.add("-", story);
    else if (fields.every((f) => f.shown && !f.drawn) && !NO_WORD.test(c) && m.symbols[k] !== 1) tally.add(c, story);
  }
  turn(0, 0);
  if (table) tally.table(-1);
  tally.gap(story);
}

/** Pictures that float over the text: the shapes of the main text's drawing that show one. */
function floating(drawings: DataView): number {
  const [all] = artRecords(drawings, 0, drawings.byteLength);
  if (all === undefined) return 0;
  // One byte before each drawing says whose it is: 0 the main text's, 1 the headers'.
  let n = 0;
  for (let p = all.end; p + 9 <= drawings.byteLength;) {
    const [one] = artRecords(drawings, p + 1, drawings.byteLength);
    if (one === undefined) break;
    if (drawings.getUint8(p) === 0) n += picturesIn(drawings, one.at, one.end);
    p = one.end;
  }
  return n;
}

export function docStands(bytes: Uint8Array): OldRead<DocStands> {
  const file = compoundFile(bytes, workMeter());
  if (file?.names.has("EncryptionInfo") === true) return { kind: "locked" };
  const main = file?.stream("WordDocument") ?? null;
  if (file === null || main === null || main.length < 0x200) return { kind: "unread", why: "it is no Word 97 to 2003 file" };
  const view = viewOf(main);
  if ((view.getUint16(0x0a, true) & ENCRYPTED) !== 0) return { kind: "locked" };
  if (view.getUint16(2, true) < WORD_97) return { kind: "unread", why: "it was saved by a Word older than 97" };
  const fib = fibOf(view, file);
  const pieces = fib === null ? [] : piecesOf(fib.table(TABLE.pieces));
  if (fib === null || pieces.length === 0) return { kind: "unread", why: "its text's list of pieces does not read" };
  const text = textOf(main, pieces);
  const runs = runStretches(view, fib.table(TABLE.runs));
  const paragraphs = paragraphStretches(view, fib.table(TABLE.paragraphs));
  const where = (of: readonly Stretch[], has: (s: Stretch) => boolean): Uint8Array => marked(text.length, pieces, of, has);
  const marks: Marks = {
    inserted: where(runs, on(SPRM.inserted)),
    deleted: where(runs, on(SPRM.deleted)),
    symbols: where(runs, (s) => s.sprms.has(SPRM.symbol)),
    pictures: where(runs, (s) => s.sprms.has(SPRM.picture) && !on(SPRM.data)(s) && !on(SPRM.object)(s)),
    table: where(paragraphs, on(SPRM.inTable)),
  };
  const tally = new DocTally();
  let from = 0;
  for (const [i, story] of STORIES.entries()) {
    const to = from + (fib.lengths[i] ?? 0);
    if (story !== null) storyInto(tally, text, from, to, story, marks);
    from = to;
  }
  tally.things.pictures += floating(fib.table(TABLE.drawings));
  // Each list of references holds a place more than it has references, and for each the bytes that tell of it.
  const references = (n: number, each: number): number => Math.max(0, Math.floor((fib.table(n).byteLength - 4) / (4 + each)));
  tally.things.footnotes = references(TABLE.footnotes, 2);
  tally.things.endnotes = references(TABLE.endnotes, 2);
  tally.things.comments = references(TABLE.comments, 30);
  return { kind: "read", stands: tally.stands(file.names.has("_VBA_PROJECT") || file.names.has("Macros")) };
}
