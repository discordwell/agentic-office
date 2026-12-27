// The things of a workbook a person would miss, on each sheet and in the book, read from the model ao opens it with. A
// thing that hangs on cells names the words of its row or column, so that one deleted with its row is not missed.
import type { OpenDocument } from "@agentic-office/contracts";
import { formatA1, type Area } from "@agentic-office/types";
import { relativeForm } from "../../core/formula/index.ts";
import { packagePart } from "../../core/index.ts";
import { marksOf, marksText } from "../../core/sheet-write/index.ts";
import type { CellModel, Hyperlink, Note, SheetModel, Validation, WorkbookModel } from "../../core/sml/index.ts";
import { areasOf } from "../xlsx/areas.ts";
import { drawnThings } from "./book-drawn.ts";
import { boxFormats, connections, pastCells, richValues } from "./book-parts.ts";
import type { LinkShown } from "./links-apart.ts";
import { onceFor } from "./once-for.ts";
import type { Holding, Thing, ThingKind } from "./things.ts";

export interface BookRead {
  readonly doc: OpenDocument;
  readonly model: WorkbookModel;
}

const a1 = (r: Area): string => formatA1(r, null);
const one = (row: number, col: number): string => a1({ top: row, bottom: row, left: col, right: col });
const area = (at: readonly Area[]): string => (at.length === 0 ? "" : `on ${at.slice(0, 2).map(a1).join(", ")}${at.length > 2 ? " …" : ""}`);

/** The words a cell shows, typed or worked out. */
export const textOf = (c: CellModel | undefined): string =>
  c === undefined ? "" : c.input.kind === "text" ? c.input.s : c.cached?.kind === "text" ? c.cached.s : "";

/** The first words of a cell's row, and the nearest above it in its column: what the cell is about. */
function about(s: SheetModel, row: number, col: number): string[] {
  const own = s.cells.row(row).map(textOf).find((t) => t !== "");
  if (own !== undefined) return [own];
  for (let r = row - 1; r > Math.max(0, row - 60); r--) {
    const above = textOf(s.cells.get(r, col));
    if (above !== "") return [above];
  }
  return [];
}
/** The words over a rule's column, its header. */
function header(s: SheetModel, at: readonly Area[]): string[] {
  const [first] = at;
  if (first === undefined) return [];
  for (let r = first.top; r >= Math.max(1, first.top - 60); r--) {
    const above = textOf(s.cells.get(r, first.left));
    if (above !== "" && r < first.top) return [above];
  }
  return [];
}

/** A reference with no quotes, dollars or sheet name in it, so that who wrote it does not tell. */
const plain = (f: string | null): string => (f ?? "").replace(/[$'\s]/gu, "").toLowerCase();
/** A rule's formula as its first cell sees it, the same on rows that moved and on each part of a range. */
const seenFrom = (f: string | null, [first]: readonly Area[]): string =>
  plain(first === undefined || f === null ? f : (relativeForm(f.replace(/\$/gu, ""), { row: first.top, col: first.left }) ?? f));

/** Rows from its top down in which a sheet has the heads of its columns. */
const HEADS = 60;
const headsKnown = new WeakMap<SheetModel, ReadonlyMap<number, string>>();
/** The first words in each column of a sheet. */
function headsOf(s: SheetModel): ReadonlyMap<number, string> {
  const known = headsKnown.get(s);
  if (known !== undefined) return known;
  const heads = new Map<number, string>();
  for (const r of s.cells.rowNumbers().slice(0, HEADS)) for (const c of s.cells.row(r)) if ((heads.get(c.at.col) ?? "") === "") heads.set(c.at.col, textOf(c));
  headsKnown.set(s, heads);
  return heads;
}
/** Those of the columns that a rule stands on; "" where it stands on none that has any. */
function columnsOf(s: SheetModel, at: readonly Area[]): string[] {
  const heads = [...headsOf(s)].filter(([col, head]) => head !== "" && at.some((a) => a.left <= col && col <= a.right)).map(([, head]) => head);
  return heads.length === 0 ? [""] : heads;
}

/** The links of the sheets with their cells' words. */
export const bookLinks = (model: WorkbookModel): LinkShown[] =>
  model.sheets.flatMap((s) =>
    s.hyperlinks.map((l) => {
      const beside = s.cells.row(l.at.top).filter((c) => c.at.col !== l.at.left).map(textOf).filter((t) => t !== "");
      return { at: `sheet "${s.name}"`, cell: a1(l.at), beside, words: textOf(s.cells.get(l.at.top, l.at.left)), to: l.target };
    }),
  );
const linkTo = (l: Hyperlink): string => l.target.replace(/^#/u, "").replace(/\/$/u, "");

/** Columns with a width of their own from which a sheet's widths are somebody's work. */
const WIDE = 3;
/** The characters by which a column's width is its own, and not the sheet's default as another program writes it. */
const OWN = 0.1;
const ownWidths = (s: SheetModel): (readonly [col: number, width: number])[] =>
  [...s.cols].flatMap(([col, c]) => (c.hidden || c.size === null || Math.abs(c.size - s.defaultWidth) <= OWN ? [] : [[col, c.size] as const]));
/** Whether each column is as wide as it was, though the file may state it as the sheet's default now, as LibreOffice does. */
export const asWide = (was: SheetModel, now: SheetModel): boolean =>
  ownWidths(was).every(([col, width]) => Math.abs((now.cols.get(col)?.size ?? now.defaultWidth) - width) <= OWN);

/** How somebody set the sheet to print. */
function printing(s: SheetModel, model: WorkbookModel): string[] {
  const { titleRows, titleCols, fitWidth, landscape } = s.print;
  return [
    ...(landscape ? ["landscape"] : []),
    ...(fitWidth ? ["one page wide"] : []),
    ...(titleRows === null ? [] : ["rows repeated at the top of each page"]),
    ...(titleCols === null ? [] : ["columns repeated at the left of each page"]),
    ...(model.names.some((n) => n.builtin === "print_area" && n.scope === s.key) ? ["print area"] : []),
  ];
}
const marks = (doc: OpenDocument, s: SheetModel): { readonly kind: "header" | "footer"; readonly words: string }[] => {
  const xml = marksOf(doc, s);
  return xml === null ? [] : [{ kind: /Header>[^<]/u.test(xml) ? "header" : "footer", words: marksText(xml) }];
};

/** What a list offers, or an input rule as it is set: "whole between 0 and 500". A second formula means something between two alone. */
function ruleSaid(v: Validation): string {
  if (v.type === "list") return v.listValues?.join(", ") ?? `the cells ${v.formula1.replace(/[$']/gu, "")}`;
  const how = v.type === "custom" ? "" : (v.operator ?? "between");
  return [v.type, how, v.formula1, /between/iu.test(how) && v.formula2 !== null ? `and ${v.formula2}` : ""].filter((t) => t !== "").join(" ");
}
/** What a rule asks of a value, as its summary says it. */
const HOW = /\bvalue (not between|between|[^\s\w]+)/u;
/** Whether the thread that a comment begins is resolved. */
const isDone = (doc: OpenDocument, n: Note): boolean =>
  [...(packagePart(doc, n.part)?.xml?.text ?? "").matchAll(/<(?:\w+:)?threadedComment\b[^>]*>/gu)].some(([open]) => open.includes(` ref="${one(n.at.row, n.at.col)}"`) && /\sdone="(?:1|true)"/u.test(open));

function sheetThings({ doc, model }: BookRead, s: SheetModel, home: string): Thing[] {
  const thing = (kind: ThingKind, same: string, words: string, place: string, beside: readonly string[] = [], edges?: readonly number[]): Thing => ({
    ...{ kind, home, same, words, place, beside },
    ...(edges === undefined ? {} : { seat: { edges } }),
  });
  const rule = (kind: ThingKind, same: string, at: readonly Area[], says: string, words = ""): Thing => ({
    ...thing(kind, same, words, area(at), header(s, at)),
    ...{ any: true, says, columns: columnsOf(s, at), cells: at },
  });
  // A rule whose cells were all taken out is on no cell, and a program that leaves it out took nothing.
  const [validations, conditional] = [s.validations.filter((v) => v.at.length > 0), s.conditional.filter((c) => c.at.length > 0)];
  return [
    ...s.charts.map((c) =>
      thing(
        "chart",
        `${c.title ?? ""} ${c.series.map((x) => plain(x.values)).join(" ")}`,
        c.title ?? c.series.map((x) => x.name ?? "").join(" "),
        c.at === null ? "" : `at ${a1(c.at)}`,
        [],
        c.at === null ? undefined : [c.at.left, c.at.top],
      ),
    ),
    ...s.notes.map((n) =>
      ({ ...thing(n.threaded ? "comment" : "note", `${n.text}`, n.text, `at ${one(n.at.row, n.at.col)}`, about(s, n.at.row, n.at.col), [n.at.col, n.at.row]), ...(n.threaded ? { resolved: isDone(doc, n) } : {}) }),
    ),
    ...s.hyperlinks.map((l) =>
      thing("link", linkTo(l), textOf(s.cells.get(l.at.top, l.at.left)) || linkTo(l), `at ${a1(l.at)}`, about(s, l.at.top, l.at.left), [l.at.left, l.at.top]),
    ),
    ...s.tables.map((t) => thing("list table", t.name.toLowerCase(), t.name, `on ${a1(t.range)}`, t.columns.slice(0, 1).map((c) => c.name))),
    ...validations.map((v) =>
      rule(v.type === "list" ? "drop-down" : "input rule", `${v.type} ${seenFrom(v.formula1, v.at)} ${seenFrom(v.formula2, v.at)}`, v.at, ruleSaid(v)),
    ),
    ...conditional.flatMap((c) =>
      c.rules.map((r) => rule("colour rule", `${r.type} ${c.rules.length === 1 ? HOW.exec(c.summary)?.[1] ?? "" : ""} ${r.formulas.map((f) => seenFrom(f, c.at)).join(" ")}`, c.at, r.words, r.words)),
    ),
    ...s.ext.filter((e) => e.known === "sparklines").map(() => thing("sparklines", "", "", "")),
    ...(s.frozen === null ? [] : [thing("panes", "", "", "")]),
    ...(s.autoFilter === null ? [] : [thing("filter", "", "", `on ${a1(s.autoFilter)}`, header(s, [s.autoFilter]))]),
    ...(s.protected ? [thing("protection", "", "", "")] : []),
    ...printing(s, model).map((words) => ({ ...thing("print setting", words, words, ""), any: true })),
    ...marks(doc, s).map(({ kind, words }) => thing(kind, words, words, "")),
    ...(ownWidths(s).length >= WIDE ? [thing("widths", "", "", "")] : []),
  ];
}

/** What stands in parts of the file that not every program knows. */
function partThings({ doc, model }: BookRead, homeOf: (s: SheetModel) => string): Thing[] {
  const [rich, boxes] = [richValues(doc), boxFormats(doc)];
  return [
    ...model.sheets.flatMap((s) => {
      const thing = (kind: ThingKind, same: string, words: string, place: string, beside: readonly string[] = []): Thing => ({ kind, home: homeOf(s), same, words, place, beside });
      const { pictures, open } = pastCells(doc, s);
      const cells = rich.size + boxes.size === 0 ? [] : s.cells.rowNumbers().flatMap((r) => [...s.cells.row(r)]);
      const boxed = cells.filter((c) => boxes.has(c.xf));
      return [
        ...pictures.map((p) => thing("picture", p.same, "", p.place)),
        ...open.map((o) => thing("open range", o.name, o.name, `on ${o.at}`)),
        ...cells.flatMap((c) => {
          const sign = c.vm === null ? undefined : rich.get(c.vm)?.picture;
          return sign === undefined ? [] : [thing("picture", sign, "", `in ${one(c.at.row, c.at.col)}`, about(s, c.at.row, c.at.col))];
        }),
        ...(boxed.length === 0 ? [] : [thing("check boxes", "", "", area(areasOf(boxed.map((c) => c.at))))]),
      ];
    }),
    ...connections(doc).map((name): Thing => ({ kind: "connection", home: "the workbook", same: name, words: name, place: "", beside: [] })),
  ];
}

/** The kinds of a sheet's kept parts told as things, by the part's own kind. */
const KEPT: Readonly<Record<string, ThingKind>> = {
  pivot_table: "pivot table",
  control: "control",
  ole: "object",
  vba: "macros",
};

/** Words as they are looked for: one space between, without case. */
const norm = (t: string): string => t.replace(/\s+/gu, " ").trim().toLowerCase();

/** `nameOf`: what the old file calls a sheet, whatever its name is now. */
export function bookHolding({ doc, model }: BookRead, nameOf: (s: SheetModel) => string = (s) => s.name): Holding {
  const homeOf = (s: SheetModel): string => `sheet "${nameOf(s)}"`;
  const words = new Map<string, Set<string>>();
  for (const s of model.sheets) {
    const own = new Set<string>();
    for (const r of s.cells.rowNumbers()) for (const c of s.cells.row(r)) if (textOf(c) !== "") own.add(norm(textOf(c)));
    words.set(homeOf(s), own);
  }
  const kept = model.kept.flatMap((k): Thing[] => {
    const kind = KEPT[k.kind];
    const sheet = model.sheets.find((s) => s.key === k.sheet);
    if (kind === undefined || (sheet === undefined && k.kind !== "vba")) return [];
    const home = sheet === undefined ? "the workbook" : homeOf(sheet);
    return [{ kind, home, same: "", words: "", place: "", beside: [] }];
  });
  // One signature part or two, the macros are one thing.
  const macros = kept.filter((t) => t.kind === "macros").slice(0, 1);
  // "OLE_LINK2" is a name that Office gives by itself to what somebody copied, "__DdeLink__12_345" LibreOffice.
  const names = model.names.flatMap((n): Thing[] =>
    n.builtin !== null || n.hidden || /^(?:OLE_LINK|__DdeLink__)[\d_]+$/iu.test(n.name) || /#REF!/u.test(n.formula)
      ? []
      : [{ kind: "name", home: "the workbook", same: n.name.toLowerCase(), words: n.name, place: "", beside: [], says: n.formula.replace(/[$']/gu, "") }],
  );
  return {
    things: [
      ...model.sheets.flatMap((s) => sheetThings({ doc, model }, s, homeOf(s))),
      ...drawnThings(doc, model, homeOf),
      ...partThings({ doc, model }, homeOf),
      ...kept.filter((t) => t.kind !== "macros"),
      ...macros,
      ...names,
    ],
    also: model.sheets.flatMap((s) =>
      s.tables.map((t): Thing => ({ kind: "filter", home: homeOf(s), same: "", words: "", place: `on ${a1(t.range)}`, beside: [] })),
    ),
    stands: (w, home) => words.get(home)?.has(norm(w)) === true,
  };
}

/** Which sheet of the new workbook each of the old one is: by its name, else by its words where they stood, else by its words where rows or columns were put in, else by its figures. */
export const sheetsNow: (was: WorkbookModel, now: WorkbookModel) => ReadonlyMap<SheetModel, SheetModel> = onceFor((was: WorkbookModel, now: WorkbookModel): ReadonlyMap<SheetModel, SheetModel> => {
  const out = new Map<SheetModel, SheetModel>();
  const free = new Set(now.sheets);
  const pair = (find: (s: SheetModel, x: SheetModel) => boolean): void => {
    for (const s of was.sheets) {
      if (out.has(s)) continue;
      const to = [...free].find((x) => find(s, x));
      if (to === undefined) continue;
      out.set(s, to);
      free.delete(to);
    }
  };
  pair((s, x) => s.name === x.name);
  pair((s, x) => alikeSheets(s, x));
  pair(sameWords);
  pair((s, x) => sameFigures(s, x, 1));
  return out;
});

const HALF = 0.5;
/** The share of a sheet's words that stand anywhere in one of another name, from which on it is that sheet, and the fewest. */
const MOST = 0.75;
const WORDS = 4;
const wordsHeld = (s: SheetModel): Set<string> => new Set(s.cells.rowNumbers().slice(0, 200).flatMap((r) => s.cells.row(r).map((c) => norm(textOf(c)))).filter((t) => t !== ""));

/** Whether most of the words of each of two sheets stand in the other, wherever. */
function sameWords(a: SheetModel, b: SheetModel): boolean {
  const [x, y] = [wordsHeld(a), wordsHeld(b)];
  const both = [...x].filter((t) => y.has(t)).length;
  return x.size >= WORDS && both >= x.size * MOST && both >= y.size * HALF;
}

/** Whether half the typed words of one sheet stand in the other, in the same cells. */
function alikeSheets(a: SheetModel, b: SheetModel): boolean {
  let [all, same] = [0, 0];
  for (const r of a.cells.rowNumbers().slice(0, 200))
    for (const c of a.cells.row(r)) {
      const t = textOf(c);
      if (t === "") continue;
      all++;
      if (textOf(b.cells.get(r, c.at.col)) === t) same++;
    }
  return all > 0 && same / all >= HALF;
}

/** What a cell holds: its formula, its number or its words; "" for none. */
export const heldIn = (c: CellModel): string => c.formula?.stored ?? (c.input.kind === "number" ? String(c.input.n) : textOf(c));
export const heldAt = (s: SheetModel, { at }: CellModel): string | null => {
  const c = s.cells.get(at.row, at.col);
  return c === undefined ? null : heldIn(c);
};
/** Figures and formulas from which a sheet is known again by those that stand where they stood, as in another language. */
const FIGURES = 10;

const cellsHeld = (s: SheetModel): CellModel[] => s.cells.rowNumbers().flatMap((r) => [...s.cells.row(r)]).filter((c) => heldIn(c) !== "");

/** Whether half the figures and formulas of `s` stand in `x`, in the same cells; `few`: of a sheet that holds nothing else, as few as these do. */
function sameFigures(s: SheetModel, x: SheetModel, few = FIGURES): boolean {
  const cells = cellsHeld(s);
  const figures = cells.filter((c) => textOf(c) === "" || c.formula !== null);
  const enough = figures.length >= FIGURES || (figures.length >= few && figures.length === cells.length);
  return enough && figures.filter((c) => heldAt(x, c) === heldIn(c)).length >= figures.length * HALF;
}

/** Whether half of what `s` holds stands in `x` too: its figures in the same cells, or, under its own name, its words in any. */
function keptAs(s: SheetModel, x: SheetModel): boolean {
  const cells = cellsHeld(s);
  if (cells.length === 0) return false;
  if (sameFigures(s, x)) return true;
  if (s.name !== x.name) return alikeSheets(s, x);
  const words = [...new Set(cells.map((c) => norm(textOf(c))).filter((t) => t !== ""))];
  const there = new Set(x.cells.rowNumbers().flatMap((r) => x.cells.row(r).map((c) => norm(textOf(c)))));
  return words.filter((w) => there.has(w)).length >= words.length * HALF;
}

/** Whether a workbook keeps a sheet of another: one that keeps none only took figures from it, and is no edit of it. */
export const keepsASheet = (was: WorkbookModel, now: WorkbookModel): boolean => was.sheets.some((s) => now.sheets.some((x) => keptAs(s, x)));
