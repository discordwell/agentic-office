// The drawings of a .doc, .xls or .ppt ([MS-ODRAW]): records in records, each with a type and a length. A shape is a
// picture where its properties name one of the file's pictures.

export interface ArtRecord {
  readonly type: number;
  readonly instance: number;
  readonly at: number;
  readonly end: number;
  /** The record holds records. */
  readonly holds: boolean;
}

/** The records that lie side by side from `at` to `end`. */
export function* artRecords(view: DataView, at: number, end: number): Generator<ArtRecord> {
  for (let p = at; p + 8 <= end;) {
    const head = view.getUint16(p, true);
    const length = view.getUint32(p + 4, true);
    const stop = Math.min(p + 8 + length, end);
    yield { type: view.getUint16(p + 2, true), instance: head >> 4, at: p + 8, end: stop, holds: (head & 0xf) === 0xf };
    p = p + 8 + length;
  }
}

/** Every record from `at` to `end` at any depth, one that holds others before those. */
export function* everyRecord(view: DataView, at: number, end: number): Generator<ArtRecord> {
  for (const r of artRecords(view, at, end)) {
    yield r;
    if (r.holds) yield* everyRecord(view, r.at, r.end);
  }
}

const PROPERTIES = 0xf00b;
/** pib: the number of the picture a shape shows; its value's top bits say how it is kept. */
const PICTURE = 0x0104;

/** Whether a shape's property record names a picture. */
export function showsPicture(view: DataView, r: ArtRecord): boolean {
  if (r.type !== PROPERTIES) return false;
  for (let k = 0; k < r.instance && r.at + 6 * k + 6 <= r.end; k++)
    if ((view.getUint16(r.at + 6 * k, true) & 0x3fff) === PICTURE) return view.getUint32(r.at + 6 * k + 2, true) !== 0;
  return false;
}

/** How many shapes in the records from `at` to `end` are pictures. */
export function picturesIn(view: DataView, at: number, end: number): number {
  let n = 0;
  for (const r of everyRecord(view, at, end)) if (showsPicture(view, r)) n++;
  return n;
}
