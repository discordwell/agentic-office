// The places of a workbook's words, before and after a save: its text cells, its notes, each chart's title, each
// sheet's name and what it prints atop and under each page; and the figures' cells those words quote. A cell keeps its
// name across the save by its row's words and its column, so a row put in above it makes it no other cell.
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { shownText } from "../../core/regions/index.ts";
import { formatA1 } from "@agentic-office/types";
import { datesIn } from "./dates.ts";
import { figuresIn } from "./figures.ts";
import type { Place } from "./places.ts";

/** A workbook and what each of its sheets prints atop and under a page, null for nothing. */
export interface Book {
  readonly model: WorkbookModel;
  readonly marks: (sheet: SheetModel) => string | null;
}

/** Text cells a workbook's words are read from; past this many only those of three words or more. */
const READ = 4000;
/** A text cell of more words than this is a sentence, whatever stands beside it. */
const LABEL = 5;

const text = (c: CellModel, m: WorkbookModel): string => shownText(c, m).shown.trim();
const isText = (c: CellModel): boolean =>
  (c.formula === null ? c.input.kind === "text" : c.cached?.kind === "text");
const words = (s: string): number => (s.match(/[\p{L}\p{N}]+/gu) ?? []).length;
const a1 = (s: SheetModel, row: number, col: number): string =>
  formatA1({ top: row, bottom: row, left: col, right: col }, s.name);

/** Each row's words, by its number: what it is about, whatever its figures are. */
const wordsOf = (s: SheetModel, m: WorkbookModel): Map<number, string> =>
  new Map(
    s.cells.rowNumbers().map((r) => [r, s.cells.row(r).filter(isText).map((c) => text(c, m)).join("|")] as const),
  );

/** The rows of `now` by those of `was`: those with the same words, and between them those that stand as far down. */
function rowsBy(was: ReadonlyMap<number, string>, now: ReadonlyMap<number, string>): Map<number, number> {
  const alone = (rows: ReadonlyMap<number, string>): Map<string, number | null> => {
    const by = new Map<string, number | null>();
    for (const [r, words] of rows) if (words !== "") by.set(words, by.has(words) ? null : r);
    return by;
  };
  const [old, own] = [alone(was), alone(now)];
  const out = new Map<number, number>();
  for (const [words, r] of old) {
    const to = own.get(words);
    if (r !== null && to !== null && to !== undefined) out.set(r, to);
  }
  const taken = new Set(out.values());
  let down = 0;
  for (const r of was.keys()) {
    const to = out.get(r);
    if (to !== undefined) down = to - r;
    else if (now.has(r + down) && !taken.has(r + down)) out.set(r, r + down);
  }
  return out;
}

/** Whether the sheet's columns moved: most of the words of its matched rows stand in another column. */
function sideways(was: SheetModel, now: SheetModel, rows: ReadonlyMap<number, number>, a: WorkbookModel, b: WorkbookModel): boolean {
  let [same, other] = [0, 0];
  for (const [r, to] of rows)
    for (const c of was.cells.row(r)) {
      if (!isText(c)) continue;
      const here = now.cells.get(to, c.at.col);
      if (here !== undefined && text(here, b) === text(c, a)) same++;
      else if (now.cells.row(to).some((x) => isText(x) && text(x, b) === text(c, a))) other++;
    }
  return other > same;
}

interface Read {
  readonly texts: Place[];
  readonly figures: Place[];
}
interface Cells extends Read {
  /** What each cell's row and column say of it, by its address. */
  readonly about: ReadonlyMap<string, string>;
}

/** A sheet's cells as places; `idOf`: the name a cell of this row keeps. */
function cellsIn(s: SheetModel, m: WorkbookModel, idOf: (row: number) => string): Cells {
  const about = new Map<string, string>();
  const [texts, figures]: [Place[], Place[]] = [[], []];
  const heads = new Map<number, string>();
  const key = `sheet ${s.key}`;
  for (const r of s.cells.rowNumbers()) {
    const cells = s.cells.row(r).filter((c) => text(c, m) !== "");
    const label = cells.find(isText);
    const first = label === undefined ? "" : text(label, m);
    for (const c of cells) {
      const shown = text(c, m);
      const place = {
        id: `${key} ${idOf(r)} ${c.at.col}`,
        at: a1(s, r, c.at.col),
        ...(c.formula === null ? {} : { computed: true as const }),
      };
      const under = `${heads.get(c.at.col) ?? ""} ${s.name}`;
      about.set(a1(s, r, c.at.col), `${first} ${under}`);
      if (isText(c)) {
        const alone = cells.length === 1 || words(shown) > LABEL;
        const row = c === label ? { cells: [shown] } : { cells: [first, shown] };
        texts.push(
          alone
            ? { ...place, text: shown, kind: r <= 2 && cells.length === 1 ? "head" : "line" }
            : { ...place, text: row.cells.join(" | "), kind: "row", ...row, table: key, under },
        );
      } else figures.push({ ...place, text: `${first} | ${shown}`, kind: "row", cells: [first, shown], table: key, under });
    }
    // A row of labels alone heads the columns under it.
    if (cells.length > 1 && cells.every(isText)) for (const c of cells) heads.set(c.at.col, text(c, m));
  }
  return { texts, figures, about };
}

/** What stands beside the cells: a sheet's name, notes, charts' titles and alt texts, and what each page repeats. */
function besideCells(s: SheetModel, book: Book, idOf: (row: number) => string, about: Cells["about"]): Place[] {
  const key = `sheet ${s.key}`;
  const marks = book.marks(s);
  return [
    { id: `${key} name`, at: `the name of sheet ${s.name}`, text: s.name, kind: "head" as const },
    ...(marks === null || marks === ""
      ? []
      : [{ id: `${key} marks`, at: `the page header or footer of ${s.name} (book.md)`, text: marks, kind: "running" as const }]),
    ...s.notes.map((n) => ({
      id: `${key} note ${idOf(n.at.row)} ${n.at.col}`,
      at: `the note on ${a1(s, n.at.row, n.at.col)}`,
      text: n.text,
      kind: "aside" as const,
      under: about.get(a1(s, n.at.row, n.at.col)) ?? "",
    })),
    ...s.charts.flatMap((c) =>
      [
        { what: "title", text: c.title },
        { what: "alt", text: c.alt },
      ].flatMap((x): Place[] =>
        x.text === null || x.text === ""
          ? []
          : [{ id: `${key} chart ${c.n} ${x.what}`, at: `the ${x.what} of ${s.name}'s chart ${c.n} (charts.md)`, text: x.text, kind: x.what === "alt" ? "unseen" : "head" }],
      ),
    ),
  ];
}

/** The figures and dates of the words, as their digits alone: what a cell must show to be one they quote. */
const digits = (places: readonly Place[]): Set<string> =>
  new Set(places.flatMap((p) => [...figuresIn(p.text).map((f) => f.n), ...datesIn(p.text).map((d) => d.days.map((x) => `${x.m}/${x.d}`).join())]));
const quotedBy = (known: ReadonlySet<string>) => (p: Place): boolean => {
  const shown = p.cells?.at(-1) ?? "";
  return (
    figuresIn(shown).some((f) => known.has(f.n)) ||
    datesIn(shown).some((d) => known.has(d.days.map((x) => `${x.m}/${x.d}`).join()))
  );
};

/** The places of a workbook's words and of the figures they quote, before and after a save, a place's id the same in both. */
export function bookPlaces(was: Book, now: Book): { readonly before: Place[]; readonly after: Place[] } {
  const [before, after]: [Read[], Read[]] = [[], []];
  for (const b of was.model.sheets) {
    if (b.kind !== "worksheet") continue;
    const a = now.model.sheets.find((s) => s.key === b.key && s.kind === "worksheet");
    const old = cellsIn(b, was.model, String);
    before.push({ texts: [...besideCells(b, was, String, old.about), ...old.texts], figures: old.figures });
    if (a === undefined) continue;
    const rows = rowsBy(wordsOf(b, was.model), wordsOf(a, now.model));
    const back = new Map([...rows].map(([r, to]) => [to, r] as const));
    const idOf = (r: number): string => String(back.get(r) ?? `new ${r}`);
    const cells = cellsIn(a, now.model, idOf);
    const moved = sideways(b, a, rows, was.model, now.model);
    after.push({ texts: [...besideCells(a, now, idOf, cells.about), ...(moved ? [] : cells.texts)], figures: moved ? [] : cells.figures });
  }
  const all = (reads: readonly Read[]): Place[] => {
    const texts = reads.flatMap((r) => r.texts);
    return texts.length <= READ ? texts : texts.filter((p) => words(p.text) > 2);
  };
  const [saidThen, saidNow] = [all(before), all(after)];
  const figures = before.flatMap((r) => r.figures).filter(quotedBy(digits([...saidThen, ...saidNow])));
  const quoted = new Set(figures.map((p) => p.id));
  return {
    before: [...saidThen, ...figures],
    after: [...saidNow, ...after.flatMap((r) => r.figures).filter((p) => quoted.has(p.id))],
  };
}
