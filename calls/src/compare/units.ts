// The lines of a file as two files are compared by them: what each reads, less the numbers that follow from others
// (a list's, a note's), and what it holds, from which its look is read when that is asked.
import {
  cellLook,
  mainDocumentPart,
  pagesLook,
  paraLook,
  related,
  relationshipsOf,
  rowLook,
  samePart,
  tableLook,
  viewOf,
  type Item,
  type LookIn,
  type ParaLook,
  type UnitKind,
  type ViewBlock,
  type Look,
} from "@agentic-office/service/core";
import type { Laid, Layout } from "../layout.ts";
import { storiesOf } from "../revisions.ts";
import type { Part } from "../types.ts";

export interface Unit extends Omit<Item, "id" | "before"> {
  readonly line: Laid;
  /** The blocks the line shows, its own first. */
  readonly blocks: readonly ViewBlock[];
  /** The names of the fields that it holds, a table's rows' too. */
  readonly names: readonly string[];
}

/** A note's number follows from the notes before it, and what some fields show from when and where they are shown. */
const NOTE = /⟦(fn|en) \d+⟧/gu;
const FIELD = /⟦field ([A-Z]+)[^":⟧]*(?:"[^"]*"[^":⟧]*)*?(: "[^⟧]*")?⟧/gu;
const SHOWN_ANEW = /^(?:PAGE|NUMPAGES|SECTIONPAGES|SECTION|DATE|TIME|FILENAME|PRINTDATE|SAVEDATE|NUMWORDS|NUMCHARS)$/u;
/** A picture's name is its program's. */
const PICTURE = /⟦((?:floating )?picture) "[^"⟧]*"/gu;
const KIND: Readonly<Partial<Record<Laid["kind"], UnitKind>>> = { table: "table", row: "row", opaque: "object", section_mark: "pages" };
/** Between a row's cells, and between a cell's paragraphs: signs no words hold. */
const CELL = "\u0001";
const PARA = "\u0002";

function wordsOf(kind: UnitKind, blocks: readonly ViewBlock[]): string {
  let out = "";
  for (const b of blocks) {
    if (b.body.k === "cell") out += CELL;
    else if (b.body.k === "text") out += `${out === "" ? "" : PARA}${b.body.text}`;
    else if (b.body.k === "opaque")
      out += `${kind === "object" ? "" : PARA}${b.body.description}${PARA}${b.body.alt ?? ""}${PARA}${(b.body.words ?? b.body.held?.map((h) => h.text) ?? []).join(PARA)}`;
  }
  if (!out.includes("⟦") && !out.includes("\t")) return out;
  return out
    .replace(NOTE, "⟦$1⟧")
    .replace(FIELD, (_, name: string, shown: string | undefined) => `⟦${name}${SHOWN_ANEW.test(name) ? "" : (shown ?? "")}⟧`)
    .replace(PICTURE, "⟦$1")
    .replace(/\t/gu, "⇥");
}

const kept = new WeakMap<Layout, ReadonlyMap<Part, readonly Unit[]>>();
/** The units of each part of the document, a table's after it; worked out once for a file that is held open. */
export function unitsOf(layout: Layout): ReadonlyMap<Part, readonly Unit[]> {
  const had = kept.get(layout);
  if (had !== undefined) return had;
  const made = unitsIn(layout);
  kept.set(layout, made);
  return made;
}
function unitsIn(layout: Layout): Map<Part, Unit[]> {
  const blocks = new Map<Laid, ViewBlock[]>();
  const parts = storiesOf(layout.doc);
  for (const [s, story] of viewOf(layout.doc).stories.entries())
    for (const [k, b] of story.blocks.entries()) {
      const line = layout.lineOn(s, k);
      if (line === undefined) continue;
      const had = blocks.get(line);
      if (had === undefined) blocks.set(line, [b]);
      else had.push(b);
    }
  const out = new Map<Part, Unit[]>();
  const tables: number[] = [];
  let part: Part | null = null;
  for (const line of layout.lines) {
    if (line.part !== part) tables.length = 0;
    part = line.part;
    const units = out.get(line.part) ?? [];
    out.set(line.part, units);
    const own = blocks.get(line) ?? [];
    const kind = KIND[line.kind] ?? "text";
    const at = units.length;
    let of = -1;
    if (kind === "row") {
      const table = line.path.slice(0, -1).join(".");
      of = tables.findLast((t) => units[t]?.line.scope === line.scope && units[t]?.line.path.join(".") === table) ?? -1;
    }
    const n = parts.get(line.scope);
    const markup = n === undefined || line.el < 0 ? "" : n.t.source.slice(n.t.start[line.el], n.t.start[n.t.pair[line.el] ?? line.el]);
    units.push({ line, at, kind, words: wordsOf(kind, own), markup, of, blocks: own, names: line.fields.map((f) => f.id) });
    if (kind === "table") tables.push(at);
  }
  for (const units of out.values()) tablesRead(units);
  return out;
}

/** Each table reads as its rows do. */
function tablesRead(units: Unit[]): void {
  const rows = Map.groupBy(units.filter((u) => u.of >= 0), (u) => u.of);
  for (const [at, some] of rows) {
    const t = units[at];
    if (t !== undefined) units[at] = { ...t, words: some.map((u) => u.words).join("\n"), names: some.flatMap((u) => u.names) };
  }
}

/** A unit's look, in the parts a line has: a paragraph's, or a row's, its cells' and their paragraphs'. */
export interface UnitLook {
  readonly own: readonly Look[];
  readonly paras: readonly ParaLook[];
}

const read = new WeakMap<Unit, UnitLook>();
export function lookOf({ doc }: Layout, u: Unit): UnitLook {
  const had = read.get(u);
  if (had !== undefined) return had;
  const wdoc = viewOf(doc).wdoc;
  const story = wdoc.stories.find((s) => s.scope === u.line.scope);
  const own: Look[] = [];
  const paras: ParaLook[] = [];
  if (story !== undefined) {
    const at: LookIn = { doc, wdoc, story };
    for (const { source: s, body } of u.blocks) {
      if (s.k === "p") paras.push(paraLook(at, s.para));
      else if (s.k === "tbl") own.push(tableLook(at, s.table));
      else if (s.k === "row") own.push(s.cell === undefined ? rowLook(s.row) : cellLook(at, s.cell, s.row, s.table));
      else if (s.k === "object") paras.push(paraLook(at, { ...s.para, pieces: [s.piece] }));
      else if (s.k === "sect") own.push(pagesLook(at, s.para.sect));
      else if (body.k === "opaque") for (const h of body.held ?? []) paras.push(paraLook(at, h.para));
    }
  }
  const made = { own, paras };
  read.set(u, made);
  return made;
}

const SETS_LOOKS = ["styles", "numbering", "theme", "settings"] as const;
/** Whether the parts that give markup its look are the same in both files, so that the same markup looks the same. */
export function sameMeaning(a: Layout, b: Layout): boolean {
  const partOf = (l: Layout, kind: (typeof SETS_LOOKS)[number]): string | null => related(relationshipsOf(l.doc, mainDocumentPart(l.doc)), kind);
  return SETS_LOOKS.every((kind) => {
    const [p, q] = [partOf(a, kind), partOf(b, kind)];
    return p === q && (p === null || samePart(a.doc, b.doc, p));
  });
}
/** Whether two units need no look at theirs: one markup, which leads to nothing outside itself. */
export const alike = (x: Unit, y: Unit): boolean => x.markup !== "" && x.markup === y.markup && !/\sr:\w+=/u.test(x.markup);
