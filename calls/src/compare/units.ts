// The lines of a file as two files are compared by them: what each reads, less the numbers that follow from others
// (a list's, a note's), and what it holds, from which its look is read when that is asked.
import {
  cellLook,
  pagesLook,
  paraLook,
  rowLook,
  tableLook,
  viewOf,
  type LookIn,
  type ParaLook,
  type ViewBlock,
  type Look,
} from "@agentic-office/service/core";
import type { Laid, Layout } from "../layout.ts";
import { storiesOf } from "../revisions.ts";
import type { Part } from "../types.ts";

export type UnitKind = "text" | "table" | "row" | "object" | "pages";
export interface Unit {
  readonly line: Laid;
  readonly at: number;
  readonly kind: UnitKind;
  /** What it reads: a row's cells, a table's rows, an object by what it is. */
  readonly words: string;
  /** Its markup as the file has it: two lines with one are the same line, if any two are. */
  readonly markup: string;
  /** The table a row is of, by its place among the units; -1 for every other line. */
  readonly of: number;
  /** The blocks the line shows, its own first. */
  readonly blocks: readonly ViewBlock[];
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

/** The units of one part of the document, a table's after it. */
export function unitsOf(layout: Layout): Map<Part, Unit[]> {
  const blocks = new Map<Laid, ViewBlock[]>();
  const parts = storiesOf(layout.doc);
  for (const story of viewOf(layout.doc).stories)
    for (const b of story.blocks) {
      const line = layout.lineAt(b.scope, b.path);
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
    units.push({ line, at, kind, words: wordsOf(kind, own), markup, of, blocks: own });
    if (kind === "table") tables.push(at);
  }
  for (const units of out.values()) tablesRead(units);
  return out;
}

/** Each table reads as its rows do. */
function tablesRead(units: Unit[]): void {
  const rows = new Map<number, string[]>();
  for (const u of units) if (u.of >= 0) rows.set(u.of, [...(rows.get(u.of) ?? []), u.words]);
  for (const [at, words] of rows) {
    const t = units[at];
    if (t !== undefined) units[at] = { ...t, words: words.join("\n") };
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
