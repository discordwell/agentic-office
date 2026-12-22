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

/** The records that hold a shape's properties: its own, and two that go on where the first has no room for them. */
const PROPERTIES = new Set([0xf00b, 0xf121, 0xf122]);
/** pib: the number of the picture a shape shows; its value's top bits say how it is kept. */
const PICTURE = 0x0104;

/** The value a shape's property record gives a property, or null for a record that does not set it. */
export function propertyOf(view: DataView, r: ArtRecord, property: number): number | null {
  if (!PROPERTIES.has(r.type)) return null;
  for (let k = 0; k < r.instance && r.at + 6 * k + 6 <= r.end; k++)
    if ((view.getUint16(r.at + 6 * k, true) & 0x3fff) === property) return view.getUint32(r.at + 6 * k + 2, true);
  return null;
}

/** Whether a shape's property record names a picture. */
export const showsPicture = (view: DataView, r: ArtRecord): boolean => (propertyOf(view, r, PICTURE) ?? 0) !== 0;

/** How many shapes in the records from `at` to `end` are pictures. */
export function picturesIn(view: DataView, at: number, end: number): number {
  let n = 0;
  for (const r of everyRecord(view, at, end)) if (showsPicture(view, r)) n++;
  return n;
}
