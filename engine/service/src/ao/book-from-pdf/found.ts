// The tables of a PDF's pages in reading order, each with its name: those the file's tags name, then, among the units
// the page's words make (ao/word-from-pdf/read.ts), those its rules box and those its words' places show. A table is
// named by its caption, over it or under it, else by the heading it stands under.
import type { PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import type { EngineChar } from "../../core/pdf/read/lines.ts";
import type { StructTree } from "../../core/pdf/read/tagged.ts";
import { linesInColumns } from "../word-from-pdf/lanes.ts";
import { pageUnits, type RawUnit } from "../word-from-pdf/read.ts";
import { withoutRepeatedHeads, withRowsOver } from "../word-from-pdf/table-ends.ts";
import { dayOf } from "./day.ts";
import type { FaceOf } from "./look.ts";
import { goneOn, standing } from "./over.ts";
import { withoutBlanks, type RawTable } from "./raw.ts";
import { GOES_ON, tablesOn, type Before, type LineIs } from "./regions.ts";
import { sidesOf } from "./sides.ts";
import { taggedTables } from "./tagged.ts";

export interface FoundTable extends RawTable {
  /** Its caption, else the heading over it; "" for neither. */
  readonly name: string;
}

/** Lines that look a table's and fall into no columns, by page. */
export interface Unread {
  readonly page: number;
  readonly rows: number;
  readonly words: string;
  /** The lines of those that part alike. */
  readonly lines: readonly TextLine[];
}

export interface Found {
  readonly tables: readonly FoundTable[];
  readonly unread: readonly Unread[];
}

export type Entry<T = RawTable> = { readonly k: "table"; readonly table: T } | { readonly k: "words"; readonly unit: RawUnit };

const wordsOf = (u: RawUnit): string => u.lines.map((l) => l.text).join(" ").replace(/\s+/gu, " ").trim();
const topOf = (lines: Iterable<TextLine>): number => Math.min(...[...lines].map((l) => l.rect.top));
const CAPTION = /^(?:table|tab\.|schedule|exhibit|annex|appendix)\s+[\dA-Z]/iu;
/** Words that can name a table: a few, no footnote's, no page's number or date. */
const canName = (text: string): boolean => /^[\p{L}\p{N}].{0,119}$/u.test(text) && /\p{L}{2}/u.test(text) && dayOf(text) === null;
const isCaption = (u: RawUnit): boolean =>
  u.lines.length <= 3 && (CAPTION.test(wordsOf(u)) || (u.kind === "caption" && canName(wordsOf(u))));

/** The lines a tagged table's head row leaves on its later pages, drawn again there and named by no tag. */
export function headsAgain(table: RawTable, model: PdfModel): TextLine[] {
  const head = new Set(table.cells.filter((c) => c.row < Math.max(1, table.head ?? 1)).flatMap((c) => c.words.flatMap((w) => w.line.text.split(/\s+/u))));
  return model.pages.slice(table.page, table.last).flatMap((p) => {
    const top = topOf(p.lines.filter((l) => table.lines.has(l)));
    return p.lines.filter((l) => !table.lines.has(l) && l.rect.bottom <= top + 1 && top - l.rect.bottom < 60 && l.text.split(/\s+/u).every((w) => head.has(w)));
  });
}

/** What a page asks of the last table of the page before, all its pages as one; null for one whose columns its words do not show. */
function beforeOf(table: RawTable, model: PdfModel, face: FaceOf): Before | null {
  const columns = standing(table).filter((s) => s !== null);
  return columns.length < table.cols ? null : { columns, goesOn: (next) => goneOn(table, next, model.pages, face) !== null };
}

/** The tables of the pages the file's tags name none on, with what of the pages is set as one and is not read. */
export function untagged(
  units: readonly RawUnit[],
  tagged: readonly RawTable[],
  used: ReadonlySet<TextLine>,
  model: PdfModel,
  running: ReadonlySet<TextLine>,
  face: FaceOf,
): { readonly tables: readonly RawTable[]; readonly unread: readonly Unread[] } {
  const taken = new Set([...used, ...tagged.flatMap((t) => [...t.lines])]);
  const unit = new Map(units.flatMap((u) => u.lines.map((l) => [l, u] as const)));
  const is = (beside: readonly TextLine[]) => (l: TextLine): ReturnType<LineIs> => {
    const u = unit.get(l);
    if (u?.k === "table") return "table";
    if (u === undefined || CAPTION.test(l.text.trim())) return "stop";
    // Words after others on their line are a cell's, not a list's: a dash for no figure, "104." cut from its "6".
    const item = u.kind === "list_item" && !beside.some((o) => o.rect.x1 < l.rect.x0 && Math.abs(o.base - l.base) < 0.85 * (l.spans[0]?.size ?? 10));
    return u.k === "heading" ? "heading" : item ? "stop" : null;
  };
  const columns = linesInColumns(units, model.pages);
  const tables: RawTable[] = [];
  const unread: Unread[] = [];
  let last: RawTable | null = null;
  model.pages.forEach((page, k) => {
    if (page.text === "scanned") return;
    const lines = page.lines.filter((l) => !taken.has(l) && !running.has(l) && unit.has(l));
    const named: RawTable | undefined = tagged.findLast((t) => t.last === k);
    const prior: RawTable | null = last?.last === k ? last : (named ?? null);
    const before = prior === null ? null : beforeOf(prior, model, face);
    const found = sidesOf(lines, units, columns).map((part, j) => tablesOn(page, k + 1, part, is(part), face, j === 0 ? before : null));
    const here = found.flatMap((f) => f.tables);
    const [first] = here;
    const whole = prior === null || first === undefined || here.length > 1 ? null : goneOn(prior, first, model.pages, face);
    last = whole ?? here.at(-1) ?? null;
    tables.push(...here);
    unread.push(...found.flatMap((f) => f.unread.map((u) => ({ page: k + 1, ...u }))));
  });
  return { tables, unread };
}

/** The pages' units with each table where the first of its lines stands among them. */
export function entriesOf<T extends { readonly lines: Iterable<TextLine> }>(units: readonly RawUnit[], tables: readonly T[], used: ReadonlySet<TextLine>): Entry<T>[] {
  const of = new Map<TextLine, T>(tables.flatMap((t) => [...t.lines].map((l) => [l, t] as const)));
  const placed = new Set<T>();
  return units.flatMap((unit): Entry<T>[] => {
    const out: Entry<T>[] = [];
    let words: TextLine[] = [];
    const end = (): void => {
      if (words.length > 0) out.push({ k: "words", unit: words.length === unit.lines.length ? unit : { ...unit, k: unit.k === "table" ? "text" : unit.k, lines: words } });
      words = [];
    };
    for (const l of unit.lines) {
      const table = of.get(l);
      if (table === undefined) {
        if (!used.has(l)) words.push(l);
        continue;
      }
      if (placed.has(table)) continue;
      end();
      placed.add(table);
      out.push({ k: "table", table });
    }
    end();
    return out;
  });
}

/** Tables that run over a page's end as one: nothing between their parts but the caption said again. */
function whole(entries: readonly Entry[], model: PdfModel, face: FaceOf): Entry[] {
  const out: Entry[] = [];
  const captioned = (at: number): string => {
    const e = out[at - 1];
    return e?.k === "words" && isCaption(e.unit) ? wordsOf(e.unit) : "";
  };
  for (const e of entries) {
    if (e.k === "words") {
      out.push(e);
      continue;
    }
    const at = out.findLastIndex((o) => o.k === "table");
    const prior = out[at];
    const between = out.slice(at + 1);
    const again = (x: Entry): boolean => {
      if (x.k !== "words" || x.unit.page !== e.table.page || x.unit.lines.length > 2) return false;
      const text = wordsOf(x.unit);
      return GOES_ON.test(text) || (captioned(at) !== "" && text === captioned(at));
    };
    const one =
      prior?.k === "table" && prior.table.last === e.table.page - 1 && between.every(again)
        ? goneOn(prior.table, e.table, model.pages, face)
        : null;
    if (one === null) out.push(e);
    else out.splice(at, out.length - at, { k: "table", table: one });
  }
  return out;
}

/** What names the table at a place among the entries: its caption over it or right under it, else the heading it is under. */
function nameAt(entries: readonly Entry[], at: number): string {
  const e = entries[at];
  if (e?.k !== "table") return "";
  if (e.table.caption !== "") return e.table.caption;
  const [over, under] = [entries[at - 1], entries[at + 1]];
  if (over?.k === "words" && isCaption(over.unit)) return wordsOf(over.unit);
  // The unit the figures are in, or a line over a few columns, may stand between a table and its caption.
  const higher = entries[at - 2];
  const short = over?.k === "words" && over.unit.page === e.table.page && over.unit.lines.length <= 2;
  if (short && higher?.k === "words" && higher.unit.page === e.table.page && CAPTION.test(wordsOf(higher.unit)) && isCaption(higher.unit)) return wordsOf(higher.unit);
  const next = entries[at + 2];
  const theirs = next?.k === "table" && under?.k === "words" && under.unit.page === next.table.page;
  if (under?.k === "words" && under.unit.page === e.table.last && isCaption(under.unit) && !theirs) return wordsOf(under.unit);
  const heading = entries.slice(0, at).findLast((x) => x.k === "words" && x.unit.k === "heading" && canName(wordsOf(x.unit)));
  return heading?.k === "words" ? wordsOf(heading.unit) : "";
}

export function foundTables(
  model: PdfModel,
  running: ReadonlySet<TextLine>,
  tree: StructTree | null,
  chars: readonly (readonly EngineChar[])[],
  face: FaceOf,
): Found {
  const { units: headed } = withoutRepeatedHeads(model.pages.flatMap((p, k) => (p.text === "scanned" ? [] : pageUnits(p, k + 1, running))));
  const units = withRowsOver(headed);
  const tagged = taggedTables(model, tree, chars).map(withoutBlanks);
  const used = new Set<TextLine>(tagged.flatMap((t) => headsAgain(t, model)));
  const { tables, unread } = untagged(units, tagged, used, model, running, face);
  const entries = whole(entriesOf(units, [...tagged, ...tables], used), model, face);
  return {
    tables: entries.flatMap((e, k) => (e.k === "table" ? [{ ...e.table, name: nameAt(entries, k) }] : [])),
    unread,
  };
}
