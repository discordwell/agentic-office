// A .xls workbook's stream ([MS-XLS] 2.1): records, each with a type, a length and its bytes, and what a cell's record
// holds. A record longer than its form allows goes on in the records of type Continue after it.

export const TYPE = {
  begin: 0x0809,
  bool: 0x0205,
  sheet: 0x0085,
  goesOn: 0x003c,
  label: 0x0204,
  date1904: 0x0022,
  end: 0x000a,
  external: 0x01ae,
  formula: 0x0006,
  locked: 0x002f,
  name: 0x0018,
  note: 0x001c,
  number: 0x0203,
  numbers: 0x00bd,
  object: 0x005d,
  shared: 0x00fc,
  small: 0x027e,
  text: 0x00fd,
  textBox: 0x01b6,
  written: 0x0207,
} as const;

export interface XlsRecord {
  readonly type: number;
  /** Where the record starts in the stream. */
  readonly start: number;
  readonly data: Uint8Array;
  readonly view: DataView;
}

export function* xlsRecords(stream: Uint8Array): Generator<XlsRecord> {
  const view = new DataView(stream.buffer, stream.byteOffset, stream.byteLength);
  for (let p = 0; p + 4 <= stream.length;) {
    const length = view.getUint16(p + 2, true);
    const at = p + 4;
    const end = Math.min(at + length, stream.length);
    yield {
      type: view.getUint16(p, true),
      start: p,
      data: stream.subarray(at, end),
      view: new DataView(stream.buffer, stream.byteOffset + at, end - at),
    };
    p = at + length;
  }
}

/** A small number as a cell keeps it ([MS-XLS] 2.5.217): a whole one of 30 bits or the top of a double, in hundredths or not. */
export function smallNumber(view: DataView, at: number): number {
  const kept = view.getUint32(at, true);
  let n: number;
  if ((kept & 2) !== 0) n = view.getInt32(at, true) >> 2;
  else {
    const double = new DataView(new ArrayBuffer(8));
    double.setUint32(4, kept & 0xfffffffc, true);
    n = double.getFloat64(0, true);
  }
  return (kept & 1) !== 0 ? n / 100 : n;
}

const WIDE = new TextDecoder("utf-16le");
const NARROW = new TextDecoder("latin1");

/** `count` letters from `at`, of one byte or two each. */
export const letters = (data: Uint8Array, at: number, count: number, wide: boolean): string =>
  (wide ? WIDE : NARROW).decode(data.subarray(at, at + count * (wide ? 2 : 1)));

/** Reads on through a record and the ones that go on from it. A text cut between two says anew how wide its letters are. */
class Parts {
  readonly #parts: readonly Uint8Array[];
  #part = 0;
  #at = 0;
  constructor(parts: readonly Uint8Array[]) {
    this.#parts = parts;
  }
  get #data(): Uint8Array {
    return this.#parts[this.#part] ?? new Uint8Array(0);
  }
  /** On to the next part where this one is read through; false at the end. */
  #on(): boolean {
    while (this.#at >= this.#data.length && this.#part < this.#parts.length) [this.#part, this.#at] = [this.#part + 1, 0];
    return this.#part < this.#parts.length;
  }
  number(bytes: 1 | 2 | 4): number {
    let n = 0;
    for (let k = 0; k < bytes && this.#on(); k++) n += (this.#data[this.#at++] ?? 0) * 2 ** (8 * k);
    return n;
  }
  skip(bytes: number): void {
    for (let left = bytes; left > 0 && this.#on();) {
      const step = Math.min(left, this.#data.length - this.#at);
      this.#at += step;
      left -= step;
    }
  }
  text(count: number, wideFirst: boolean): string {
    let [out, wide, left] = ["", wideFirst, count];
    while (left > 0) {
      if (this.#at >= this.#data.length) {
        if (!this.#on()) break;
        wide = (this.number(1) & 1) !== 0;
      }
      const size = wide ? 2 : 1;
      const step = Math.min(left, Math.floor((this.#data.length - this.#at) / size));
      if (step === 0) break;
      out += letters(this.#data, this.#at, step, wide);
      this.#at += step * size;
      left -= step;
    }
    return out;
  }
}

/** The texts cells share ([MS-XLS] 2.4.265), each with its runs' looks and its sound in signs passed over. */
export function sharedTexts(parts: readonly Uint8Array[]): string[] {
  const p = new Parts(parts);
  p.skip(4);
  const count = p.number(4);
  const out: string[] = [];
  for (let i = 0; i < count; i++) {
    const length = p.number(2);
    const flags = p.number(1);
    const runs = (flags & 8) !== 0 ? p.number(2) : 0;
    const sounds = (flags & 4) !== 0 ? p.number(4) : 0;
    out.push(p.text(length, (flags & 1) !== 0));
    p.skip(4 * runs + sounds);
  }
  return out;
}

/** A text box's letters: `count` of them in the records that go on from it, the first byte of each its width. */
export const boxText = (parts: readonly Uint8Array[], count: number): string => {
  const p = new Parts([new Uint8Array(0), ...parts]);
  return p.text(count, false);
};
