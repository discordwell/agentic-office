// The places of a workbook's words, before and after a save: its text cells, its notes, each chart's title, each
// sheet's name and what it prints atop and under each page; and the figures' cells those words quote. A cell keeps its
// name across the save by its row's words and its column, so a row put in above it makes it no other cell.
import type { CellModel, SheetModel, WorkbookModel } from "../../core/sml/index.ts";
import { shownText } from "../../core/regions/index.ts";
import { columnLetters, formatA1 } from "@agentic-office/types";
import { datesIn } from "./dates.ts";
import { figuresIn } from "./figures.ts";
import { exactOf, finerIn, type Exact } from "./finer.ts";
import type { Place } from "./places.ts";
import { isRecord, recordLabels } from "./records.ts";
import { amount } from "./sums.ts";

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

/** The address of any cell of a sheet, whose name is quoted once for them all. */
function addressIn(s: SheetModel): (row: number, col: number) => string {
  const sheet = a1(s, 1, 1).slice(0, -"A1".length);
  return (row, col) => `${sheet}${columnLetters(col)}${row}`;
}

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
  // The next old row that has its own: a row of words that others have too stands before it.
  const next = new Map<number, number>();
  let below = Infinity;
  for (const r of [...was.keys()].toReversed()) {
    next.set(r, below);
    below = out.get(r) ?? below;
  }
  const alike = Map.groupBy(now.keys(), (r) => now.get(r) ?? "");
  let [down, above] = [0, 0];
  for (const [r, words] of was) {
    const to = out.get(r);
    if (to === undefined) {
      const isHere = now.has(r + down) && !taken.has(r + down);
      // A "Total" that rows were put in over, on a sheet with another one.
      const own = words === "" || (isHere && now.get(r + down) === words) ? undefined : alike.get(words)?.find((n) => n > above && n < (next.get(r) ?? Infinity) && !taken.has(n));
      const at = own ?? (isHere ? r + down : undefined);
      if (at === undefined) continue;
      out.set(r, at);
      if (own === undefined) continue;
      taken.add(own);
      down = own - r;
      above = own;
    } else {
      down = to - r;
      above = to;
    }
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
  /** What the cell of each figure holds, by its place's id. */
  readonly exact: ReadonlyMap<string, Exact>;
  /** Its rows whole, for what a row or a column works out. */
  readonly rows: Place[];
}
interface Cells extends Read {
  /** What each cell's row and column say of it, by its address, on a sheet with notes. */
  readonly about: ReadonlyMap<string, string>;
}

/** Rows and columns of a sheet read whole; one of more is data no one typed a sum under. */
const ROWS = 3000;
const COLUMNS = 40;

/** The cells a reader sees of each row, with what each shows: none that is empty or that a merge covers. */
function shownRows(s: SheetModel, m: WorkbookModel): Map<number, readonly { readonly c: CellModel; readonly shown: string }[]> {
  const covered = new Set<CellModel>();
  const rows = s.cells.rowNumbers();
  const last = rows.at(-1) ?? 0;
  for (const g of s.merges)
    for (let r = g.top; r <= Math.min(g.bottom, last); r++)
      for (const c of s.cells.row(r))
        if (c.at.col >= g.left && c.at.col <= g.right && (r > g.top || c.at.col > g.left)) covered.add(c);
  return new Map(
    rows.map((r) => [r, s.cells.row(r).flatMap((c) => {
      const shown = covered.has(c) ? "" : text(c, m);
      return shown === "" ? [] : [{ c, shown }];
    })] as const),
  );
}
type Shown = ReturnType<typeof shownRows>;

/** Each row of the sheet whole, its cells by their columns from A. */
function wholeRows(s: SheetModel, m: WorkbookModel, shown: Shown, idOf: (row: number) => string): Map<number, Place> {
  if (shown.size > ROWS) return new Map();
  const key = `sheet ${s.key}`;
  const address = addressIn(s);
  const width = Math.min(COLUMNS, Math.max(0, ...[...shown.values()].map((cs) => cs.at(-1)?.c.at.col ?? 0)));
  return new Map(
    [...shown].flatMap(([r, cs]): [number, Place][] => {
      const cells = Array.from({ length: width }, () => "");
      const [formulas, rounded] = [new Set<number>(), new Set<number>()];
      for (const { c, shown: words } of cs) {
        if (c.at.col > width) continue;
        cells[c.at.col - 1] = words;
        if (c.formula !== null) formulas.add(c.at.col - 1);
        const [holds, shows] = [exactOf(c, m), amount(words)];
        if (holds !== null && shows !== null && Math.abs(Math.abs(holds.n) - Math.abs(shows)) > 1e-9) rounded.add(c.at.col - 1);
      }
      const [from, to] = [cs[0]?.c.at.col, cs.at(-1)?.c.at.col];
      if (from === undefined || to === undefined) return [];
      const at = formatA1({ top: r, bottom: r, left: from, right: Math.min(to, width) }, s.name);
      const ats = cells.map((_, k) => address(r, k + 1));
      return [[r, { id: `${key} row ${idOf(r)}`, at, text: cells.join(" | "), kind: "row", cells, formulas, ...(rounded.size > 0 ? { rounded } : {}), ats, table: `${key} rows` }]];
    }),
  );
}

/** The rows of each record of versions the sheet holds, its labels' row first: rows one under the other from it. */
function loggedIn(whole: ReadonlyMap<number, Place>): Map<number, Place> {
  const out = new Map<number, Place>();
  for (const [r, head] of whole) {
    if (out.has(r) || !recordLabels(head.cells ?? [])) continue;
    const under: [number, Place][] = [];
    for (let k = r + 1, p = whole.get(k); p !== undefined; k++, p = whole.get(k)) under.push([k, p]);
    if (!isRecord(head.cells ?? [], under.map(([, p]) => p.cells ?? []))) continue;
    for (const [k, p] of [[r, head] as const, ...under]) out.set(k, { ...p, table: `${p.table ?? ""} from ${head.id}` });
  }
  return out;
}

/** A sheet's cells as places; `idOf`: the name a cell of this row keeps. */
function cellsIn(s: SheetModel, m: WorkbookModel, idOf: (row: number) => string): Cells {
  const about = new Map<string, string>();
  const [texts, figures]: [Place[], Place[]] = [[], []];
  const exact = new Map<string, Exact>();
  const heads = new Map<number, string>();
  const key = `sheet ${s.key}`;
  const rows = shownRows(s, m);
  const whole = wholeRows(s, m, rows, idOf);
  const logged = loggedIn(whole);
  const address = addressIn(s);
  for (const [r, cells] of rows) {
    const log = logged.get(r);
    if (log !== undefined) {
      texts.push(log);
      continue;
    }
    const label = cells.find(({ c }) => isText(c));
    for (const { c, shown } of cells) {
      const at = address(r, c.at.col);
      const place = { id: `${key} ${idOf(r)} ${c.at.col}`, at, text: shown, ...(c.formula === null ? {} : { computed: true as const }) };
      const under = `${heads.get(c.at.col) ?? ""} ${s.name}`;
      const first = label === undefined ? "" : label.shown;
      if (s.notes.length > 0) about.set(at, `${first} ${under}`);
      const alone = isText(c) && (cells.length === 1 || words(shown) > LABEL);
      if (alone) texts.push({ ...place, kind: r <= 2 && cells.length === 1 ? "head" : "line" });
      else {
        const row = { ...place, kind: "row" as const, table: key };
        const holds = exactOf(c, m);
        if (holds !== null) exact.set(place.id, holds);
        (isText(c) ? texts : figures).push(c === label?.c ? { ...row, under } : { ...row, label: first, under: `${first} ${under}` });
      }
    }
    // A row of labels alone heads the columns under it.
    if (cells.length > 1 && cells.every(({ c }) => isText(c))) for (const { c, shown } of cells) heads.set(c.at.col, shown);
  }
  return { texts, figures, exact, about, rows: [...whole.values()] };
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
const digits = (p: Place): string[] => [
  ...figuresIn(p.text).map((f) => f.n),
  ...datesIn(p.text).map((d) => d.days.map((x) => `${x.m}/${x.d}`).join()),
];
/** A figure's digits less its signs and what pads it: two that differ here are not one figure. */
const bare = (s: string): string => s.replace(/\D/gu, "").replace(/0+$/u, "");

/** Which cells show a figure or a day the words give. */
function quotedIn(said: readonly Place[]): (cell: Place) => boolean {
  const known = new Set(said.flatMap(digits));
  const near = new Set(said.flatMap((p) => figuresIn(p.text).map((f) => bare(f.text))));
  const dated = [...known].some((d) => d.includes("/"));
  return (p) => (near.has(bare(p.text)) || (dated && /\p{L}{3}|\d\D\d/u.test(p.text))) && digits(p).some((d) => known.has(d));
}

/** Cells a save changed that no words quote, as many as tell that it changed the workbook. */
const CHANGED = 20;

export interface BookPlaces {
  readonly before: Place[];
  readonly after: Place[];
  readonly rows: { readonly before: Place[]; readonly after: Place[] };
}

/** The places of a workbook's words and of the figures they quote, before and after a save, a place's id the same in both. */
export function bookPlaces(was: Book, now: Book): BookPlaces {
  const [before, after]: [Read[], Read[]] = [[], []];
  for (const b of was.model.sheets) {
    if (b.kind !== "worksheet") continue;
    const a = now.model.sheets.find((s) => s.key === b.key && s.kind === "worksheet");
    const old = cellsIn(b, was.model, String);
    before.push({ ...old, texts: [...besideCells(b, was, String, old.about), ...old.texts] });
    if (a === undefined) continue;
    const rows = rowsBy(wordsOf(b, was.model), wordsOf(a, now.model));
    const back = new Map([...rows].map(([r, to]) => [to, r] as const));
    const idOf = (r: number): string => String(back.get(r) ?? `new ${r}`);
    const cells = cellsIn(a, now.model, idOf);
    const beside = besideCells(a, now, idOf, cells.about);
    if (sideways(b, a, rows, was.model, now.model)) after.push({ texts: beside, figures: [], exact: new Map(), rows: [] });
    else after.push({ ...cells, texts: [...beside, ...cells.texts] });
  }
  const all = (reads: readonly Read[]): Place[] => {
    const texts = reads.flatMap((r) => r.texts);
    return texts.length <= READ ? texts : texts.filter((p) => words(p.text) > 2);
  };
  const [saidThen, saidNow] = [all(before), all(after)];
  const is = new Map(after.flatMap((r) => r.figures).map((p) => [p.id, p]));
  const figures = before.flatMap((r) => r.figures);
  const quoted = figures.filter(quotedIn([...saidThen, ...saidNow]));
  const changed = figures.filter((p) => p.computed !== true && (is.get(p.id)?.text ?? p.text) !== p.text);
  const kept = [...new Set([...quoted, ...changed.slice(0, CHANGED)])];
  const held = (reads: readonly Read[]): Map<string, Exact> => new Map(reads.flatMap((r) => [...r.exact]));
  const finer = finerIn(saidThen, figures, held(before), held(after));
  // A cell that was empty tells nothing of what was so; a record's new row does.
  const had = new Set(saidThen.map((p) => p.id));
  return {
    before: [...saidThen, ...kept, ...finer.before],
    after: [...saidNow.filter((p) => had.has(p.id) || p.cells !== undefined), ...kept.flatMap((p) => is.get(p.id) ?? []), ...finer.after],
    rows: { before: before.flatMap((r) => r.rows), after: after.flatMap((r) => r.rows) },
  };
}
