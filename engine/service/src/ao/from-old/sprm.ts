// The properties of a .doc's runs and paragraphs ([MS-DOC] 2.9.33 to 2.9.35 and 2.9.113): pages of 512 bytes, each a
// list of places in the text and, for each stretch between two, the changes to its style (sprms).

export interface Stretch {
  /** Where the stretch lies in the file, from its first byte to past its last. */
  readonly from: number;
  readonly to: number;
  readonly sprms: ReadonlyMap<number, number>;
}

/** An operand's length by the kind the sprm's top three bits name; 0 for one that begins with its own length. */
const OPERAND = [1, 1, 2, 4, 2, 2, 0, 3];
const TABLE_DEFINITION = 0xd608;

/** Each sprm of a list with its operand's first bytes as a number. */
function sprmsIn(view: DataView, at: number, end: number): Map<number, number> {
  const out = new Map<number, number>();
  for (let p = at; p + 2 < end;) {
    const sprm = view.getUint16(p, true);
    p += 2;
    const fixed = OPERAND[sprm >> 13] ?? 1;
    const length =
      fixed > 0 ? fixed : sprm === TABLE_DEFINITION && p + 2 <= end ? view.getUint16(p, true) + 1 : view.getUint8(p) + 1;
    out.set(sprm, fixed === 4 && p + 4 <= end ? view.getUint32(p, true) : fixed === 2 && p + 2 <= end ? view.getUint16(p, true) : view.getUint8(p));
    p += length;
  }
  return out;
}

const PAGE = 512;

/**
 * The stretches the pages of one table (a PlcBteChpx or PlcBtePapx) name: `entry`, the bytes one of a page's entries
 * takes, and `start`, where its sprms begin and end from the byte the entry points to.
 */
function stretches(
  main: DataView,
  table: DataView,
  entry: number,
  start: (at: number) => readonly [number, number],
): Stretch[] {
  const pages = Math.floor((table.byteLength - 4) / 8);
  const out: Stretch[] = [];
  for (let i = 0; i < pages; i++) {
    const page = (table.getUint32(4 * (pages + 1) + 4 * i, true) & 0x3fffff) * PAGE;
    if (page + PAGE > main.byteLength) continue;
    const count = main.getUint8(page + PAGE - 1);
    for (let k = 0; k < count && 4 * (count + 1) + entry * k < PAGE; k++) {
      const offset = 2 * main.getUint8(page + 4 * (count + 1) + entry * k);
      const [at, end] = offset === 0 ? [0, 0] : start(page + offset);
      out.push({
        from: main.getUint32(page + 4 * k, true),
        to: main.getUint32(page + 4 * k + 4, true),
        sprms: sprmsIn(main, at, Math.min(end, page + PAGE)),
      });
    }
  }
  return out;
}

export const runStretches = (main: DataView, table: DataView): Stretch[] =>
  stretches(main, table, 1, (at) => [at + 1, at + 1 + main.getUint8(at)]);

/** A paragraph's entry is 13 bytes; its sprms follow a length in words, or 0 and then the length, and its style's number. */
export const paragraphStretches = (main: DataView, table: DataView): Stretch[] =>
  stretches(main, table, 13, (at) => {
    const words = main.getUint8(at);
    return words === 0 ? [at + 4, at + 2 + 2 * main.getUint8(at + 1)] : [at + 3, at + 2 * words];
  });
