// A piece of a worksheet's rows read in one pass over its text, for rows as every program writes them: in order, each
// with its number, each cell with its address, a formula, a value or a plain inline text in it and nothing else. It
// takes only what tokenizeXml would, and gives up at the first character that is otherwise: the piece is then read by
// its tokens (cells.ts), which say the same of it more slowly.
import { ERROR_VALUES } from "@agentic-office/contracts";
import { MAX_COLS } from "@agentic-office/types";
import type { XfIndex } from "@agentic-office/types";
import { decodeText } from "../xml/escape.ts";
import type { TextPiece } from "../xml/pieces.ts";
import { Columns, FORMULA, HOLDS, META, type Meta } from "./columns.ts";
import type { RawFormula } from "./formulas.ts";
import type { LineProps } from "./model.ts";
import { decodeXstring } from "./strings.ts";

/** What the scan of a part's pieces shares. */
export interface ScanNames {
  /** The prefix the rows and cells are written with, "x:" or "". */
  readonly prefix: string;
  /** The namespace of each prefix bound round the rows. */
  readonly bound: ReadonlyMap<string, string>;
  /** The two as one text: rows of the same text read the same under the same names. */
  readonly key: string;
}

const REFERENCE = /&(?:lt|gt|amp|apos|quot|#(\d{1,7})|#x([0-9A-Fa-f]{1,6}));/uy;
const NAME = /^[A-Za-z_][\w.-]*(?::[A-Za-z_][\w.-]*)?$/u;
const SPACE = 0x20;
const [GT, LT, SLASH, EQ, AMP, BRACKET] = [0x3e, 0x3c, 0x2f, 0x3d, 0x26, 0x5d];
const ERRORS: ReadonlyMap<string, number> = new Map(ERROR_VALUES.map((e, k) => [e, k]));

/** Thrown where a piece is not as every program writes one. */
const OTHERWISE = new Error("rows written otherwise");

/** The columns in the making, taken over from one piece to the next: a piece takes a copy of what it filled. */
class Room {
  size = 0;
  cols = new Uint16Array(0);
  xfs = new Int32Array(0);
  kinds = new Uint8Array(0);
  values = new Float64Array(0);
  starts = new Uint32Array(0);
  ends = new Uint32Array(0);

  atLeast(size: number): void {
    if (size <= this.size) return;
    this.size = size;
    this.cols = new Uint16Array(size);
    this.xfs = new Int32Array(size);
    this.kinds = new Uint8Array(size);
    this.values = new Float64Array(size);
    this.starts = new Uint32Array(size);
    this.ends = new Uint32Array(size);
  }
}
const ROOM = new Room();

/** The least text a cell takes, `<c r="A1"/>`, less one. */
const LEAST = 10;

class Scan {
  readonly #s: string;
  readonly #from: number;
  readonly #end: number;
  #p: number;
  readonly #names: ScanNames;
  /** The names that attributes had, each with a bit of its own among those of one tag. */
  readonly #known = new Map<string, number>();
  readonly #tags: { readonly row: string; readonly c: string; readonly f: string; readonly v: string; readonly is: string; readonly t: string; readonly endRow: string; readonly endC: string; readonly endF: string; readonly endV: string; readonly endIs: string; readonly endT: string };
  // What the attributes of the tag read last say.
  #value = "";

  constructor(piece: TextPiece, names: ScanNames) {
    this.#s = piece.source;
    this.#from = piece.from;
    this.#p = piece.from;
    this.#end = piece.to;
    this.#names = names;
    const p = names.prefix;
    this.#tags = { row: `<${p}row`, c: `<${p}c`, f: `<${p}f`, v: `<${p}v`, is: `<${p}is>`, t: `<${p}t`, endRow: `</${p}row>`, endC: `</${p}c>`, endF: `</${p}f>`, endV: `</${p}v>`, endIs: `</${p}is>`, endT: `</${p}t>` };
  }

  run(): Columns {
    ROOM.atLeast(Math.ceil((this.#end - this.#from) / LEAST) + 1);
    const rows: number[] = [];
    const first: number[] = [];
    const props: (readonly [number, LineProps])[] = [];
    const byHand: number[] = [];
    const texts: string[] = [];
    const formulas = new Map<number, RawFormula>();
    const metas = new Map<number, Meta>();
    const s = this.#s;
    const tags = this.#tags;
    let n = 0;
    let [top, bottom] = [0, 0];
    for (this.#space(); this.#p < this.#end; this.#space()) {
      this.#take(tags.row);
      const row = this.#row(props, byHand);
      if (row.r <= bottom) throw OTHERWISE;
      if (top === 0) top = row.r;
      bottom = row.r;
      if (row.isEmpty) continue;
      const from = n;
      let last = 0;
      for (this.#space(); s.charCodeAt(this.#p + 1) !== SLASH; this.#space()) {
        const start = this.#p;
        this.#take(tags.c);
        last = this.#cell(n, row.r, last, texts, formulas, metas);
        ROOM.starts[n] = start - this.#from;
        ROOM.ends[n] = this.#p - this.#from;
        n++;
      }
      this.#take(tags.endRow);
      if (n > from) {
        rows.push(row.r);
        first.push(from);
      }
    }
    first.push(n);
    return new Columns({
      isInOrder: true,
      top,
      bottom,
      rows: Uint32Array.from(rows),
      first: Uint32Array.from(first),
      cols: ROOM.cols.slice(0, n),
      xfs: ROOM.xfs.slice(0, n),
      kinds: ROOM.kinds.slice(0, n),
      values: ROOM.values.slice(0, n),
      starts: ROOM.starts.slice(0, n),
      ends: ROOM.ends.slice(0, n),
      texts,
      formulas,
      metas,
      props,
      byHand,
    });
  }

  #take(tag: string): void {
    if (!this.#s.startsWith(tag, this.#p)) throw OTHERWISE;
    this.#p += tag.length;
  }

  #space(): void {
    const s = this.#s;
    for (;;) {
      const c = s.charCodeAt(this.#p);
      if (this.#p >= this.#end || (c !== SPACE && c !== 0x0a && c !== 0x0d && c !== 0x09)) return;
      this.#p++;
    }
  }

  /** An attribute's name and value from the space before it, or "" at the tag's end. The value holds no reference. */
  #attribute(): string {
    const s = this.#s;
    const c0 = s.charCodeAt(this.#p);
    if (c0 === GT || c0 === SLASH) return "";
    if (c0 !== SPACE) throw OTHERWISE;
    this.#space();
    const c = s.charCodeAt(this.#p);
    if (c === GT || c === SLASH) return "";
    const equals = s.indexOf("=", this.#p);
    if (equals < 0 || equals - this.#p > 60) throw OTHERWISE;
    const name = s.slice(this.#p, equals);
    const quote = s.charCodeAt(equals + 1);
    if (quote !== 0x22 && quote !== 0x27) throw OTHERWISE;
    let q = equals + 2;
    for (; ; q++) {
      const d = s.charCodeAt(q);
      if (d === quote) break;
      if (!(d >= SPACE && d < 0xd800) || d === LT || d === AMP) throw OTHERWISE;
    }
    this.#value = s.slice(equals + 2, q);
    this.#p = q + 1;
    return name;
  }

  /** The bit of an attribute's name, whose prefix is bound; another prefix of the same namespace is another name. */
  #bit(name: string): number {
    const known = this.#known.get(name);
    if (known !== undefined) return known;
    if (!NAME.test(name) || name === "xmlns" || name.startsWith("xmlns:") || this.#known.size > 29) throw OTHERWISE;
    const colon = name.indexOf(":");
    if (colon > 0) {
      const prefix = name.slice(0, colon);
      const uri = prefix === "xml" ? "" : this.#names.bound.get(prefix);
      if (uri === undefined) throw OTHERWISE;
      for (const other of this.#known.keys())
        if (other.endsWith(name.slice(colon)) && this.#names.bound.get(other.slice(0, other.indexOf(":"))) === uri) throw OTHERWISE;
    }
    const bit = 1 << this.#known.size;
    this.#known.set(name, bit);
    return bit;
  }

  /** The tag's end: whether it closes the element too. */
  #closed(): boolean {
    const s = this.#s;
    const isEmpty = s.charCodeAt(this.#p) === SLASH;
    if (isEmpty) this.#p++;
    if (s.charCodeAt(this.#p) !== GT) throw OTHERWISE;
    this.#p++;
    return isEmpty;
  }

  #row(props: (readonly [number, LineProps])[], byHand: number[]): { readonly r: number; readonly isEmpty: boolean } {
    let seen = 0;
    let [r, s, outline] = [0, 0, 0];
    let [hidden, formatted, custom] = [false, false, false];
    let size: number | null = null;
    for (let name = this.#attribute(); name !== ""; name = this.#attribute()) {
      const bit = this.#bit(name);
      if ((seen & bit) !== 0) throw OTHERWISE;
      seen |= bit;
      switch (name) {
        case "r":
          r = whole(this.#value);
          break;
        case "s":
          s = whole(this.#value);
          break;
        case "outlineLevel":
          outline = whole(this.#value);
          break;
        case "hidden":
          hidden = truth(this.#value);
          break;
        case "customFormat":
          formatted = truth(this.#value);
          break;
        case "customHeight":
          custom = truth(this.#value);
          break;
        case "ht": {
          const n = Number(this.#value);
          if (this.#value.trim() === "" || !Number.isFinite(n)) throw OTHERWISE;
          size = n;
        }
      }
    }
    if (r === 0 || r > 9_999_999) throw OTHERWISE;
    if (hidden || outline !== 0 || formatted || size !== null) {
      const xf = formatted ? (s as XfIndex) : null;
      const last = props.at(-1)?.[1];
      const isLike = last !== undefined && last.hidden === hidden && last.outline === outline && last.xf === xf && last.size === size;
      props.push([r, isLike ? last : { hidden, outline, xf, size }]);
    }
    if (size !== null && custom) byHand.push(r);
    return { r, isEmpty: this.#closed() };
  }

  /** The cell's attributes and what it holds, filed as cell `n`; its column. */
  #cell(n: number, row: number, last: number, texts: string[], formulas: Map<number, RawFormula>, metas: Map<number, Meta>): number {
    const s = this.#s;
    let seen = 0;
    let [col, xf] = [0, 0];
    let [cm, vm]: [number | null, number | null] = [null, null];
    let type = "n";
    for (;;) {
      const c = s.charCodeAt(this.#p);
      if (c === GT || c === SLASH) break;
      if (c !== SPACE) throw OTHERWISE;
      const name = s.charCodeAt(this.#p + 1);
      if (name === SPACE || name === GT || name === SLASH) {
        this.#p++;
        continue;
      }
      if (s.charCodeAt(this.#p + 2) === EQ && (name === 0x72 || name === 0x73 || name === 0x74)) {
        const quote = s.charCodeAt(this.#p + 3);
        if (quote !== 0x22 && quote !== 0x27) throw OTHERWISE;
        let q = this.#p + 4;
        const bit = name === 0x72 ? 1 : name === 0x73 ? 2 : 4;
        if ((seen & bit) !== 0) throw OTHERWISE;
        seen |= bit;
        if (bit === 1) {
          let d = s.charCodeAt(q);
          for (; d >= 0x41 && d <= 0x5a; d = s.charCodeAt(++q)) col = col * 26 + d - 0x40;
          let own = 0;
          for (; d >= 0x30 && d <= 0x39; d = s.charCodeAt(++q)) own = own * 10 + d - 0x30;
          if (d !== quote || own !== row || col === 0 || col > MAX_COLS) throw OTHERWISE;
        } else if (bit === 2) {
          const start = q;
          let d = s.charCodeAt(q);
          for (; d >= 0x30 && d <= 0x39; d = s.charCodeAt(++q)) xf = xf * 10 + d - 0x30;
          if (d !== quote || q === start || xf > 999_999_999) throw OTHERWISE;
        } else {
          const start = q;
          while (s.charCodeAt(q) !== quote) if (++q - start > 9) throw OTHERWISE;
          type = s.slice(start, q);
        }
        this.#p = q + 1;
        continue;
      }
      switch (this.#attribute()) {
        case "cm":
          if ((seen & 8) !== 0) throw OTHERWISE;
          seen |= 8;
          cm = whole(this.#value);
          break;
        case "vm":
          if ((seen & 16) !== 0) throw OTHERWISE;
          seen |= 16;
          vm = whole(this.#value);
          break;
        // A phonetic text is shown: no part of what the cell holds.
        case "ph":
          if ((seen & 32) !== 0) throw OTHERWISE;
          seen |= 32;
          break;
        default:
          throw OTHERWISE;
      }
    }
    if (col <= last) throw OTHERWISE;
    ROOM.cols[n] = col;
    ROOM.xfs[n] = xf;
    let kind = cm === null && vm === null ? 0 : META;
    if (kind !== 0) metas.set(n, { cm, vm });
    let value = 0;
    if (!this.#closed()) {
      this.#space();
      if (s.charCodeAt(this.#p + this.#tags.f.length - 1) === 0x66 && s.startsWith(this.#tags.f, this.#p)) {
        formulas.set(n, this.#formula());
        kind |= FORMULA;
        this.#space();
      }
      if (s.startsWith(this.#tags.v, this.#p)) {
        this.#p += this.#tags.v.length;
        const text = this.#text(this.#tags.endV);
        switch (type) {
          case "n": {
            const number = Number(text);
            if (Number.isFinite(number) && text.trim() !== "") {
              kind |= HOLDS.number;
              value = number;
            }
            break;
          }
          case "s":
            // An index that is none reads as no text.
            value = whole(text);
            kind |= HOLDS.shared;
            break;
          case "str":
            value = texts.push(decodeXstring(text)) - 1;
            kind |= HOLDS.text;
            break;
          case "b": {
            const b = text.trim();
            value = b === "1" || b === "true" ? 1 : 0;
            kind |= HOLDS.bool;
            break;
          }
          case "e": {
            const error = ERRORS.get(text.trim());
            value = error ?? texts.push(text) - 1;
            kind |= error === undefined ? HOLDS.text : HOLDS.error;
            break;
          }
          default:
            throw OTHERWISE;
        }
        this.#space();
      } else if (type === "inlineStr" && s.startsWith(this.#tags.is, this.#p)) {
        this.#p += this.#tags.is.length;
        this.#take(this.#tags.t);
        value = texts.push(decodeXstring(this.#text(this.#tags.endT))) - 1;
        kind |= HOLDS.text;
        this.#take(this.#tags.endIs);
        this.#space();
      }
      this.#take(this.#tags.endC);
    }
    ROOM.kinds[n] = kind;
    ROOM.values[n] = value;
    return col;
  }

  #formula(): RawFormula {
    this.#p += this.#tags.f.length;
    let seen = 0;
    const a = new Map<string, string>();
    for (let name = this.#attribute(); name !== ""; name = this.#attribute()) {
      const bit = this.#bit(name);
      if ((seen & bit) !== 0) throw OTHERWISE;
      seen |= bit;
      a.set(name, this.#value);
    }
    const si = a.get("si");
    const text = this.#closed() ? "" : this.#content(this.#tags.endF);
    if (a.size === 0) return { ...PLAIN, text };
    return {
      t: a.get("t") ?? "normal",
      ref: a.get("ref"),
      si: si === undefined ? null : whole(si),
      text,
      r1: a.get("r1"),
      r2: a.get("r2"),
      dt2D: truth(a.get("dt2D") ?? "0"),
      dtr: truth(a.get("dtr") ?? "0"),
    };
  }

  /** The text of a <v> or <t> from behind its name on: it has no attribute but xml:space. */
  #text(end: string): string {
    const name = this.#s.charCodeAt(this.#p) === GT ? "" : this.#attribute();
    if (name !== "" && (name !== "xml:space" || this.#attribute() !== "")) throw OTHERWISE;
    return this.#closed() ? "" : this.#content(end);
  }

  /** Character data up to the end tag, as a reader sees it. */
  #content(end: string): string {
    const s = this.#s;
    const from = this.#p;
    let q = from;
    let isPlain = true;
    for (;;) {
      const c = s.charCodeAt(q);
      if (c >= SPACE && c < 0xd800 && c !== LT && c !== AMP && c !== BRACKET) {
        q++;
        continue;
      }
      if (c === LT) break;
      if (c === AMP) {
        REFERENCE.lastIndex = q;
        const m = REFERENCE.exec(s);
        if (m === null || !isCharacter(m[1] === undefined ? (m[2] === undefined ? SPACE : Number.parseInt(m[2], 16)) : Number(m[1]))) throw OTHERWISE;
        q = REFERENCE.lastIndex;
        isPlain = false;
      } else if (c === BRACKET) {
        if (s.startsWith("]]>", q)) throw OTHERWISE;
        q++;
      } else if (c === 0x09 || c === 0x0a || c === 0x0d) {
        if (c === 0x0d) isPlain = false;
        q++;
      } else if (c >= 0xd800 && c <= 0xdbff) {
        const d = s.charCodeAt(q + 1);
        if (!(d >= 0xdc00 && d <= 0xdfff)) throw OTHERWISE;
        q += 2;
      } else if (c >= 0xe000 && c <= 0xfffd) q++;
      else throw OTHERWISE;
    }
    this.#p = q;
    this.#take(end);
    const raw = s.slice(from, q);
    return isPlain ? raw : decodeText(raw);
  }
}

const PLAIN = { t: "normal", ref: undefined, si: null, r1: undefined, r2: undefined, dt2D: false, dtr: false } as const;

/** Whether a character reference may name it (XML 1.0, Char). */
const isCharacter = (c: number): boolean =>
  c === 0x09 || c === 0x0a || c === 0x0d || (c >= SPACE && c <= 0xd7ff) || (c >= 0xe000 && c <= 0xfffd) || (c >= 0x10000 && c <= 0x10ffff);

/** A whole number as every program writes one. */
function whole(text: string): number {
  if (!/^\d{1,9}$/u.test(text)) throw OTHERWISE;
  return Number(text);
}

function truth(text: string): boolean {
  if (text === "1" || text === "true") return true;
  if (text === "0" || text === "false") return false;
  throw OTHERWISE;
}

/** The piece's cells; null where it is not as every program writes one. */
export function scanned(piece: TextPiece, names: ScanNames): Columns | null {
  try {
    return new Scan(piece, names).run();
  } catch (error) {
    if (error === OTHERWISE) return null;
    throw error;
  }
}
