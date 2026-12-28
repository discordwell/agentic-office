// The reference-holder registry: every place that holds coordinates is one holder, so a structural op or a sheet
// rename or delete asks one registry, and a holder that cannot rewrite refuses the op before anything is written. The
// worksheet holders are here, the part holders in parts/. parts/kept.ts refuses an op next to what no holder rewrites.
import type { OpenDocument, RefusalReason } from "@agentic-office/contracts";
import type { CellAt, PartName } from "@agentic-office/types";
import { later } from "../later.ts";
import type { PartEdit } from "../opc/index.ts";
import { spliceXml, type XmlSplice } from "../xml/index.ts";
import { TextPiece } from "../xml/pieces.ts";
import { cellsHolder } from "./cells.ts";
import { formulaAttrsHolder } from "./formula-attrs.ts";
import {
  hyperlinksHolder,
  ignoredErrorsHolder,
  mergesHolder,
  protectedRangesHolder,
} from "./lists.ts";
import { namesHolder } from "./names.ts";
import { chartSeriesHolder } from "./parts/charts.ts";
import { drawingsHolder } from "./parts/drawings.ts";
import { extX14Holder } from "./parts/ext.ts";
import { keptGuard } from "./parts/kept.ts";
import { notesHolder, threadedHolder } from "./parts/notes.ts";
import { pivotSourcesHolder } from "./parts/pivots.ts";
import { tablesHolder } from "./parts/tables.ts";
import { partSource } from "./parts/xml.ts";
import { conditionalHolder, validationHolder } from "./rules.ts";
import {
  autofilterHolder,
  breaksHolder,
  colsHolder,
  dimensionHolder,
  viewsHolder,
} from "./sheet-ranges.ts";
import { laidRound, roundOf } from "./sheet-xml.ts";
import { inPlace } from "./span.ts";
import {
  opOf,
  Rewrites,
  type PieceEdit,
  type AnyChange,
  type BrokenRef,
  type HolderBook,
  type HolderChange,
  type HolderKind,
  type ReferenceHolder,
  type Rewrite,
  type RewrittenCell,
  type Widened,
} from "./types.ts";

export { Rewrites } from "./types.ts";
export type {
  AnyChange,
  BrokenRef,
  HolderBook,
  HolderChange,
  HolderEdits,
  HolderKind,
  HolderOp,
  HolderResult,
  ReferenceHolder,
  Rewrite,
  RewrittenCell,
  SheetRemoval,
  SheetRename,
  TabChange,
  Widened,
} from "./types.ts";

/** One per kind, in the order of HolderKind. */
export const HOLDERS: readonly ReferenceHolder[] = [
  cellsHolder,
  formulaAttrsHolder,
  namesHolder,
  mergesHolder,
  conditionalHolder,
  validationHolder,
  hyperlinksHolder,
  autofilterHolder,
  tablesHolder,
  dimensionHolder,
  viewsHolder,
  colsHolder,
  breaksHolder,
  ignoredErrorsHolder,
  protectedRangesHolder,
  extX14Holder,
  notesHolder,
  threadedHolder,
  drawingsHolder,
  chartSeriesHolder,
  pivotSourcesHolder,
];

/** Every holder's rewrite of one change, merged: the part edits, and what the receipt and the guards need. */
export interface Rewritten {
  readonly edits: readonly PartEdit[];
  readonly removed: readonly string[];
  readonly broken: readonly BrokenRef[];
  readonly cells: readonly RewrittenCell[];
  readonly rewrites: Rewrites;
  readonly widened: readonly Widened[];
  readonly strings: number;
  readonly declared: readonly CellAt[];
  /** Rewrites counted by holder, for the receipt's structure facts. */
  readonly counts: Readonly<Record<string, number>>;
}

/** Appends without spreading into a call: a large sheet's lists outgrow a call's arguments and overflow the stack. */
function add<T>(to: T[], from: readonly T[]): void {
  for (const x of from) to.push(x);
}

/** What holds coordinates beside a sheet's own cells and lines. */
const BESIDE: ReadonlySet<HolderKind> = new Set(["names", "merges", "conditional", "validation", "hyperlinks", "autofilter", "tables", "ignored_errors", "protected_ranges", "ext_x14", "notes", "threaded_comments", "chart_series", "pivot_sources"]);

const wholly = ({ moves: _, ...c }: HolderChange): HolderChange => c;

/** The parts with their splices, those of a worksheet's rows piece by piece. */
export function laidOn(doc: OpenDocument, byPart: ReadonlyMap<PartName, readonly XmlSplice[]>, pieces: readonly PieceEdit[]): PartEdit[] {
  const inPieces = Map.groupBy(pieces, (p) => p.part);
  return [...new Set([...byPart.keys(), ...inPieces.keys()])].map((part): PartEdit => {
    const splices = byPart.get(part) ?? [];
    const pieced = roundOf(doc, part);
    if (pieced === null) return { part, text: spliceXml(partSource(doc, part), splices) };
    // Rows that come into a sheet without one stand in what was round none.
    if (pieced.pieces.length === 0) {
      const { head, tail } = laidRound(pieced, splices);
      return { part, text: head + tail };
    }
    const own = Map.groupBy(inPieces.get(part) ?? [], (p) => p.piece);
    const rows = pieced.pieces.flatMap((p, k): TextPiece[] => {
      const edits = own.get(k)?.flatMap((e) => e.splices()) ?? [];
      if (edits.length === 0) return [p];
      const text = spliceXml(p.text, edits);
      // Numbers, addresses and escaped formulas in the place of others: nothing that could end or begin an element.
      return text === "" ? [] : [new TextPiece(text, 0, text.length, p, [])];
    });
    return { part, pieced: { ...laidRound(pieced, splices), pieces: rows } };
  });
}

/** Asks every holder that takes this kind of change; the first refusal stops it. Splices on one part are applied
 * together, so none may overlap. `isBeside`: the cells stand where they go already, and all else follows them. */
export function rewriteAll(
  book: HolderBook,
  c: AnyChange,
  isBeside = false,
): Rewritten | { readonly refused: RefusalReason } {
  // Neither rows joined in place nor headings reworded move a cell or a sheet's name that a kept part reads.
  const still = "kind" in c ? c.kind === "rename_columns" : inPlace(c);
  const kept = still ? null : keptGuard(book, c);
  return kept === null ? askHolders(book, c, isBeside) : { refused: kept };
}

/** rewriteAll whatever part nobody rewrites may refer to: for a copy, whose first sheet stays as it is. */
export function askHolders(book: HolderBook, c: AnyChange, isBeside = false): Rewritten | { readonly refused: RefusalReason } {
  const op = opOf(c);
  const byPart = new Map<PartName, XmlSplice[]>();
  const pieces: PieceEdit[] = [];
  const all = { removed: [] as string[], broken: [] as BrokenRef[], cells: [] as RewrittenCell[] };
  const rewrites = new Rewrites();
  const widened: Widened[] = [];
  const counts: Record<string, number> = {};
  let strings = 0;
  const declared: CellAt[] = [];
  for (const h of HOLDERS) {
    if (!h.ops.includes(op) || (isBeside && !BESIDE.has(h.kind))) continue;
    // A formula over several cells goes with them, whatever else a change of some columns moves.
    const r = h.rewrite(book, h.kind === "formula_attrs" && !("kind" in c) ? wholly(c) : c);
    if ("refused" in r) return r;
    for (const p of r.splices) byPart.set(p.part, (byPart.get(p.part) ?? []).concat(p.splices));
    add(pieces, r.pieces);
    add(all.removed, r.removed);
    add(all.broken, r.broken);
    add(all.cells, r.cells);
    rewrites.add(r.rewrites);
    add(widened, r.widened);
    strings += r.strings;
    add(declared, r.declared);
    if (r.rewrites.count > 0) counts[h.kind] = (counts[h.kind] ?? 0) + r.rewrites.count;
  }
  const edits = later(() => laidOn(book.doc, byPart, pieces));
  return {
    get edits() {
      return edits();
    },
    ...all,
    rewrites,
    widened,
    strings,
    declared,
    counts,
  };
}
