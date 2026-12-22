// What stands in an Excel 97 to 2003 workbook (.xls, [MS-XLS]): each sheet's values, which of them formulas work out,
// its notes, and the workbook's pictures, charts, text boxes and names, read from its records.
import type { CellValue, ErrorValue } from "@agentic-office/contracts";
import { compoundFile } from "../../core/opc/ole2.ts";
import { workMeter } from "../../core/xml/index.ts";
import { isOwnName, place, type BookCell, type BookSheet, type BookStands } from "./book-types.ts";
import type { OldRead } from "./types.ts";
import { wordsIn } from "./words.ts";
import { boxText, letters, sharedTexts, smallNumber, TYPE, xlsRecords, type XlsRecord } from "./xls-records.ts";

const ERRORS: Readonly<Record<number, ErrorValue>> = {
  0x00: "#NULL!",
  0x07: "#DIV/0!",
  0x0f: "#VALUE!",
  0x17: "#REF!",
  0x1d: "#NAME?",
  0x24: "#NUM!",
  0x2a: "#N/A",
};
const EXCEL_97 = 0x0600;
const CHART = 0x0020;
/** A sheet of the kind that holds a macro's text. */
const MODULE = 6;
/** An object that is a picture, and those that are buttons, boxes to tick and other controls. */
const PICTURE = 8;
const isControl = (kind: number): boolean => kind === 7 || (kind >= 0x0b && kind <= 0x14);

const number = (n: number): CellValue => ({ kind: "number", n });
const text = (s: string): CellValue => ({ kind: "text", s });
const flagged = (code: number, isError: boolean): CellValue =>
  isError ? { kind: "error", e: ERRORS[code] ?? "#VALUE!" } : { kind: "bool", b: code !== 0 };

/** A text of its own in a record: its length in two bytes, how wide its letters are, and the letters. */
const ownText = (r: XlsRecord, at: number): string =>
  letters(r.data, at + 3, r.view.getUint16(at, true), ((r.data[at + 2] ?? 0) & 1) !== 0);

interface SheetHead {
  readonly name: string;
  readonly hidden: boolean;
  readonly start: number;
}

function headOf(r: XlsRecord): SheetHead | null {
  if (r.data[5] === MODULE) return null;
  return {
    start: r.view.getUint32(0, true),
    hidden: ((r.data[4] ?? 0) & 3) !== 0,
    name: letters(r.data, 8, r.data[6] ?? 0, ((r.data[7] ?? 0) & 1) !== 0),
  };
}

/** A name a person gave: none that Excel keeps for itself, hides, or gives to a macro. */
function nameOf(r: XlsRecord): string | null {
  if ((r.view.getUint16(0, true) & 0x2f) !== 0) return null;
  const name = letters(r.data, 15, r.data[3] ?? 0, ((r.data[14] ?? 0) & 1) !== 0);
  return isOwnName(name) ? null : name.toLowerCase();
}

/** One sheet's records read into its cells and notes, and the book's drawings into its counts. */
class SheetReader {
  readonly cells = new Map<string, BookCell>();
  readonly #texts: readonly string[];
  /** The cell whose formula's text the next record holds. */
  #waits: string | null = null;
  readonly #boxes = new Map<number, string>();
  readonly #notes = new Map<string, number>();
  /** The number of the object last read, whose text box comes after it, or null for a control's. */
  #object: number | null = null;
  pictures = 0;

  constructor(texts: readonly string[]) {
    this.#texts = texts;
  }

  #put(at: string, value: CellValue, formula: string | null = null): void {
    if (value.kind !== "text" || value.s !== "") this.cells.set(at, { value, formula });
  }

  see(r: XlsRecord, on: readonly Uint8Array[]): void {
    const { view: v } = r;
    if (r.type === TYPE.written) {
      if (this.#waits !== null) this.#put(this.#waits, text(ownText(r, 0)), "");
      this.#waits = null;
    } else if (r.type === TYPE.object) {
      const kind = v.getUint16(4, true);
      this.#object = isControl(kind) ? null : v.getUint16(6, true);
      if (kind === PICTURE) this.pictures++;
    } else if (r.type === TYPE.textBox) {
      if (this.#object !== null) this.#boxes.set(this.#object, boxText(on, v.getUint16(10, true)));
    } else if (r.type === TYPE.note)
      this.#notes.set(place(v.getUint16(0, true) + 1, v.getUint16(2, true) + 1), v.getUint16(6, true));
    else this.#cell(r);
  }

  #cell(r: XlsRecord): void {
    const { view: v } = r;
    const at = (col = v.getUint16(2, true)): string => place(v.getUint16(0, true) + 1, col + 1);
    if (r.type === TYPE.text) this.#put(at(), text(this.#texts[v.getUint32(6, true)] ?? ""));
    else if (r.type === TYPE.label) this.#put(at(), text(ownText(r, 6)));
    else if (r.type === TYPE.number) this.#put(at(), number(v.getFloat64(6, true)));
    else if (r.type === TYPE.small) this.#put(at(), number(smallNumber(v, 6)));
    else if (r.type === TYPE.bool) this.#put(at(), flagged(r.data[6] ?? 0, r.data[7] === 1));
    else if (r.type === TYPE.formula) this.#formula(r, at());
    else if (r.type === TYPE.numbers)
      for (let k = 4, col = v.getUint16(2, true); k + 6 < r.data.length; k += 6, col++) this.#put(at(col), number(smallNumber(v, k + 2)));
  }

  /** A formula's last value: a number, or by its marks a text in the record after it, a truth value, an error or none. */
  #formula(r: XlsRecord, at: string): void {
    if (r.view.getUint16(12, true) !== 0xffff) this.#put(at, number(r.view.getFloat64(6, true)), "");
    else if (r.data[6] === 0) this.#waits = at;
    else if (r.data[6] !== 3) this.#put(at, flagged(r.data[8] ?? 0, r.data[6] === 2), "");
  }

  get notes(): Map<string, string> {
    return new Map([...this.#notes].map(([at, id]) => [at, this.#boxes.get(id) ?? ""]));
  }
  /** The words of the boxes that are no note's. */
  get boxes(): string[] {
    const notes = new Set(this.#notes.values());
    return [...this.#boxes].flatMap(([id, s]) => (notes.has(id) ? [] : wordsIn(s)));
  }
}

/** The bytes of the records that go on from record `k`. */
function goingOn(all: readonly XlsRecord[], k: number): Uint8Array[] {
  const out: Uint8Array[] = [];
  for (let i = k + 1; all[i]?.type === TYPE.goesOn; i++) out.push(all[i]?.data ?? new Uint8Array(0));
  return out;
}

export function xlsStands(bytes: Uint8Array): OldRead<BookStands> {
  const file = compoundFile(bytes, workMeter());
  if (file?.names.has("EncryptionInfo") === true) return { kind: "locked" };
  const stream = file?.stream("Workbook") ?? file?.stream("Book") ?? null;
  if (file === null || stream === null) return { kind: "unread", why: "it is no Excel 97 to 2003 workbook" };
  const all = [...xlsRecords(stream)];
  if (all.some((r) => r.type === TYPE.locked)) return { kind: "locked" };
  if (all[0]?.type !== TYPE.begin || all[0].view.getUint16(0, true) !== EXCEL_97)
    return { kind: "unread", why: "it was saved by an Excel older than 97" };
  const heads = all.flatMap((r) => (r.type === TYPE.sheet ? (headOf(r) ?? []) : []));
  const shared = all.findIndex((r) => r.type === TYPE.shared);
  const texts = shared < 0 ? [] : sharedTexts([all[shared]?.data ?? new Uint8Array(0), ...goingOn(all, shared)]);
  const read = heads.map((h) => {
    const reader = new SheetReader(texts);
    let depth = 0;
    for (let k = all.findIndex((r) => r.start === h.start); k >= 0 && k < all.length; k++) {
      const r = all[k];
      if (r === undefined) break;
      if (r.type === TYPE.begin) depth++;
      // A chart in the sheet is a part of its own, whose cells are the chart's.
      else if (depth === 1 && r.type !== TYPE.end) reader.see(r, goingOn(all, k));
      if (r.type === TYPE.end && --depth === 0) break;
    }
    return { h, reader };
  });
  const sheets: BookSheet[] = read.map(({ h, reader }) => ({ name: h.name, hidden: h.hidden, cells: reader.cells, notes: reader.notes, clock: new Set() }));
  // A file's own cells are read through a list of this kind too, marked by a length no name has.
  const others = all.filter((r) => r.type === TYPE.external && ![0x0401, 0x3a01].includes(r.view.getUint16(2, true))).length;
  return {
    kind: "read",
    stands: {
      sheets,
      from1904: all.some((r) => r.type === TYPE.date1904 && r.data[0] === 1),
      pictures: read.reduce((n, { reader }) => n + reader.pictures, 0),
      charts: all.filter((r) => r.type === TYPE.begin && r.view.getUint16(2, true) === CHART).length,
      boxes: read.flatMap(({ reader }) => reader.boxes),
      names: all.flatMap((r) => (r.type === TYPE.name ? (nameOf(r) ?? []) : [])),
      linked: 0,
      others,
      macros: file.names.has("_VBA_PROJECT_CUR") || file.names.has("_VBA_PROJECT"),
    },
  };
}
