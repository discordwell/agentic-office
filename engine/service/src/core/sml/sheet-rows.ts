// A worksheet's part taken apart: the text round its rows by its tokens, and its rows piece by piece (scan.ts, or by
// their tokens where they are written otherwise). A piece is read once for as long as it is held, so of a part that a
// write changed only what it changed is read.
import type { PackageRefusal } from "@agentic-office/contracts";
import type { Steps } from "@agentic-office/contracts/turns";
import type { LazyXml } from "../opc/xml-part.ts";
import { tagName, tokenAt } from "../xml/access.ts";
import type { WorkMeter } from "../xml/meter.ts";
import { boundRound, joined, pieceOf, pieceTokens, type TextPiece, type Pieced } from "../xml/pieces.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { readRows } from "./cells.ts";
import type { Columns } from "./columns.ts";
import { once } from "./once.ts";
import { scanned, type ScanNames } from "./scan.ts";
import { NO_ROWS, type SheetRows } from "./store.ts";

/** A part's tokens without its rows, and its rows. */
export interface SheetText {
  readonly round: XmlTokens;
  readonly rows: SheetRows;
}
export type SheetTextRead =
  | { readonly ok: true; readonly text: SheetText }
  | { readonly ok: false; readonly refusal: PackageRefusal };

const READ = new WeakMap<LazyXml, { readonly date1904: boolean; readonly read: SheetTextRead }>();

/** In steps, one for each piece of its rows. */
export function* sheetText(xml: LazyXml, date1904: boolean, meter: WorkMeter): Steps<SheetTextRead> {
  const had = READ.get(xml);
  if (had?.date1904 === date1904) return had.read;
  const text = yield* byLook(xml, date1904, meter);
  const read: SheetTextRead = text === null ? byTokens(xml, date1904, meter) : { ok: true, text };
  READ.set(xml, { date1904, read });
  return read;
}

/** What the rows are read by, made once for each text round them. */
const namesIn = (round: XmlTokens, head: string): ScanNames =>
  once(round, "names", [], () => {
    const list = tokenAt(round, head.length - 1);
    const name = tagName(round, list);
    const bound = boundRound(round, list);
    const prefix = name.slice(0, name.length - "sheetData".length);
    return { prefix, bound, key: JSON.stringify([prefix, ...bound]) };
  });

/** The part in pieces as its text looks; null where a piece turns out to hold something else than rows in order. */
function* byLook(xml: LazyXml, date1904: boolean, meter: WorkMeter): Steps<SheetText | null> {
  const pieced = xml.pieced;
  const round = pieced === null ? null : xml.round.tokenize(meter);
  if (pieced === null || round?.ok !== true) return null;
  const { tokens } = round.xml;
  const names = namesIn(tokens, pieced.head);
  const columns: Columns[] = [];
  let bottom = 0;
  for (const p of pieced.pieces) {
    const c = columnsOf(p, names, date1904, meter);
    if (c === null || (c.top !== 0 && c.top <= bottom)) return null;
    bottom = Math.max(bottom, c.bottom);
    columns.push(c);
    yield;
  }
  return { round: tokens, rows: { head: pieced.head, pieces: pieced.pieces, columns } };
}

const PIECES = new WeakMap<TextPiece, { readonly key: string; readonly columns: Columns }>();

/** A piece's cells; null where it holds no rows whole, or some that do not say where they stand. */
function columnsOf(p: TextPiece, names: ScanNames, date1904: boolean, meter: WorkMeter): Columns | null {
  const key = `${date1904} ${names.key}`;
  const had = PIECES.get(p);
  if (had?.key === key) return had.columns;
  meter.units += p.length;
  let columns = scanned(p, names);
  if (columns === null) {
    const t = pieceTokens(p, names.bound);
    const read = t === null ? null : readRows(t, names.prefix, date1904);
    if (read?.isPlaced !== true) return null;
    columns = read.columns;
  }
  PIECES.set(p, { key, columns });
  return columns;
}

/** The part by all its tokens, its rows in one piece: they say why it does not read, or how. */
function byTokens(xml: LazyXml, date1904: boolean, meter: WorkMeter): SheetTextRead {
  const read = xml.tokenize(meter);
  if (!read.ok) return read;
  const pieced = pieceOf(read.xml.tokens);
  if (pieced === null) return { ok: true, text: { round: read.xml.tokens, rows: NO_ROWS } };
  xml.inOnePiece(pieced);
  const round = xml.round.tokens;
  const names = namesIn(round, pieced.head);
  const columns = pieced.pieces.flatMap((p) => {
    const t = pieceTokens(p, names.bound);
    return t === null ? [] : [readRows(t, names.prefix, date1904).columns];
  });
  return { ok: true, text: { round, rows: { head: pieced.head, pieces: pieced.pieces, columns } } };
}

/** The part's text with other pieces in place of its own. */
export const withPieces = (was: Pieced, pieces: readonly TextPiece[]): string => joined({ ...was, pieces });
