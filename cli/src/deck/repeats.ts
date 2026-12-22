// Lines copied with their anchors. An anchor names one unit, so of the lines that hold it one is that unit and every
// other is a new line of its words, read without the anchor before anything compares the files. The unit's own line is
// one under its own piece, as the folder shows it where any is so, else the first. A piece's line copied on its slide is
// read as new with every line under it, as is one copied to another slide that a save copies whole (whole-copy.ts), its
// own line where it was, or cut there: its piece goes from its own slide once the copy is made (replaces.ts); a row's or a column's cells keep, beside the text, whose look they copy. Any other line of
// another slide's piece, and a new or a copied slide's file, are left to their own readings.
import { allPieces, parseSlide, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { BULLET } from "./diff-paras.ts";
import { knownOf, type DeckBase } from "./folder.ts";
import { copiesWhole } from "./kinds.ts";

/** The cells a row line's cells were copied from, by `cellsKey`: one a cell, null for one typed with no anchor. */
export type CopiedCells = ReadonlyMap<string, readonly (string | null)[]>;

/** The piece a new piece's lines were copied from with their anchors, by `cellsKey` of its line. */
export type CopiedPieces = ReadonlyMap<string, string>;

export const cellsKey = (file: string, line: number): string => `${file}:${line}`;

/** One place an anchor stands. */
interface Stand {
  readonly anchor: string;
  readonly file: string;
  readonly line: number;
  /** The last line of the block it heads: a piece's; its own line for a paragraph or a cell. */
  readonly last: number;
  /** The anchor it stands under: its piece's, its notes' or its slide's; null under a new piece. */
  readonly under: string | null;
  readonly kind: "piece" | "words" | "cell";
  /** A cell's place in its row, of so many. */
  readonly cell: { readonly at: number; readonly of: number };
}

const NO_CELL = { at: 0, of: 0 };

/** The places of a slide's file in order, each piece before what stands under it. */
function standsOf(doc: SlideDoc, file: string, slide: string): Stand[] {
  const words = (xs: PieceNode["paras"], under: string | null): Stand[] =>
    xs.flatMap((x) =>
      x.anchor === null
        ? []
        : [{ anchor: x.anchor, file, line: x.line, last: x.line, under, kind: "words" as const, cell: NO_CELL }],
    );
  const pieces = (ps: readonly PieceNode[], under: string | null): Stand[] =>
    ps.flatMap((p) => [
      ...(p.anchor === null
        ? []
        : [{ anchor: p.anchor, file, line: p.line, last: p.last, under, kind: "piece" as const, cell: NO_CELL }]),
      ...words(p.paras, p.anchor),
      ...p.rows.flatMap((r) =>
        r.cells.flatMap((c, at) => {
          const cell = { at, of: r.cells.length };
          const place = { file, line: r.line, last: r.line, under: p.anchor, kind: "cell" as const, cell };
          return c.anchor === null ? [] : [{ anchor: c.anchor, ...place }];
        }),
      ),
      ...pieces(p.members, p.anchor),
    ]);
  return [...pieces(doc.pieces, slide), ...words(doc.notes?.paras ?? [], doc.notes?.anchor ?? null)];
}

const linesIn = (text: string | undefined): string[] => (text ?? "").split("\n");
const within = (blocks: readonly Stand[], s: Stand): boolean =>
  blocks.some((b) => b !== s && b.kind === "piece" && b.file === s.file && s.line >= b.line && s.line <= b.last);

/** Where each unit of the deck stands in the folder as laid out: under what, on which slide, its line's text. */
interface Home {
  readonly under: string | null;
  readonly slide: string;
  readonly shown: string;
}

/** The slide files whose lines are their slide's: not a new slide's, a second file of a slide or one refused whole. */
export function ownFiles(base: DeckBase, files: ReadonlyMap<string, string>, refused: ReadonlySet<string>): Map<string, SlideDoc> {
  const out = new Map<string, SlideDoc>();
  const heads = new Set<string>();
  for (const file of [...files.keys()].filter((f) => f.startsWith("slides/") && !refused.has(f)).sort()) {
    const doc = parseSlide(files.get(file) ?? "", knownOf(base), base.layouts);
    const slide = doc.head?.anchor ?? null;
    if (slide === null || heads.has(slide) || !base.slides.some((s) => s.anchor === slide)) continue;
    heads.add(slide);
    out.set(file, doc);
  }
  return out;
}

/**
 * The places whose anchor another line is the unit of, or that stand under such a piece's; `taken`, the pieces of
 * other slides that are.
 */
function copiesOf(
  stands: readonly Stand[],
  taken: readonly Stand[],
  home: ReadonlyMap<string, Home>,
  textAt: (s: Stand) => string,
): Stand[] {
  const at = new Map<string, Stand[]>();
  for (const s of stands) at.set(s.anchor, [...(at.get(s.anchor) ?? []), s]);
  if (taken.length === 0 && at.size === stands.length) return [];
  const out: Stand[] = [...taken];
  /** Whether a unit is copied with a piece it stands under: one of the lines the folder shows under that piece. */
  const isOf = (s: Stand, b: Stand): boolean => {
    let up = home.get(s.anchor)?.under ?? null;
    while (up !== null && up !== b.anchor) up = home.get(up)?.under ?? null;
    return up !== null;
  };
  const rank = (s: Stand, h: Home): number => (h.under === s.under ? 2 : 0) + (h.shown === textAt(s) ? 1 : 0);
  // A piece comes before what stands under it, so its copies' lines are known when theirs are read.
  for (const [anchor, h] of home) {
    const all = (at.get(anchor) ?? []).filter((s) => !taken.includes(s));
    const free = all.filter((s) => !out.some((b) => within([b], s) && isOf(s, b)));
    const best = Math.max(...free.map((s) => rank(s, h)));
    const own = free.find((s) => rank(s, h) === best);
    out.push(...all.filter((s) => s !== own));
  }
  return out;
}

/** A row's line without the anchors of the cells at `drop`. */
function rowWithout(line: string, drop: ReadonlySet<number>): string {
  let k = -1;
  return line.replace(/\\\||\|( ?)(\{[a-z0-9]+\} ?)?/gu, (m, space: string | undefined, a: string | undefined) => {
    if (m === "\\|") return m;
    k++;
    return a !== undefined && drop.has(k) ? `|${space ?? ""}` : m;
  });
}

/** A list's number as its lines are typed with it, `2.` or `b)`. */
const NUMBERED = /^(?:\d+|[a-z]+)[.)]$/u;

/** A line without the anchor it starts with, its drawn bullet as the one a new line is typed with. */
function wordsWithout(line: string, drawn: string | undefined): string {
  const [, indent = "", words = ""] = /^(\s*)\{[a-z0-9]+\} ?(.*)$/u.exec(line) ?? [];
  const mark = `${drawn ?? BULLET} `;
  return `${indent}${words.startsWith(mark) ? `${BULLET} ${words.slice(mark.length)}` : words}`;
}

const FLAG = /^\s*⚑/u;

/** Takes the ⚑ lines under a copy's line away: they are of the unit it was copied from. */
function unflag(lines: string[], s: Stand): void {
  for (let i = s.line; i < lines.length && (i < s.last || FLAG.test(lines[i] ?? "")); i++)
    if (FLAG.test(lines[i] ?? "")) lines[i] = "";
}

export interface Once {
  readonly files: ReadonlyMap<string, string>;
  readonly noted: readonly Noted[];
  readonly copied: CopiedCells;
  readonly pieces: CopiedPieces;
}

/** The base's pieces whose lines the agent's file of their own slide does not hold. */
export function cutFrom(base: DeckBase, files: ReadonlyMap<string, string>): ReadonlySet<string> {
  const known = knownOf(base);
  const typed = [...files.values()].map((t) => ({ slide: /^#\s*\{([a-z0-9]+)\}/u.exec(t)?.[1], t }));
  return new Set(
    base.slides.flatMap((s) => {
      const own = typed.filter((x) => x.slide === s.anchor);
      return allPieces(parseSlide(base.files[s.file] ?? "", known, base.layouts).pieces).flatMap((p) =>
        p.anchor === null || own.some((x) => x.t.includes(`{${p.anchor ?? ""}}`)) ? [] : [p.anchor],
      );
    }),
  );
}

/** Where each unit of the base stands, and the pieces of it a save copies whole. */
function homesIn(base: DeckBase): { readonly home: Map<string, Home>; readonly whole: ReadonlySet<string> } {
  const known = knownOf(base);
  const home = new Map<string, Home>();
  const whole = new Set<string>();
  const places = new Set(Object.values(base.layouts).flat());
  for (const s of base.slides) {
    const text = base.files[s.file] ?? "";
    const doc = parseSlide(text, known, base.layouts);
    for (const x of standsOf(doc, s.file, s.anchor))
      home.set(x.anchor, { under: x.under, slide: s.anchor, shown: linesIn(text)[x.line - 1] ?? "" });
    for (const p of allPieces(doc.pieces)) if (p.anchor !== null && copiesWhole(p, places)) whole.add(p.anchor);
  }
  return { home, whole };
}

/**
 * The agent's files with each anchor on one line, its unit's; `refused`, the files no line of which is written; `cut`,
 * pieces whose lines on another slide are no copy where their own stand again, as the save has put them back.
 */
export function onceEach(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
  refused: ReadonlySet<string>,
  cut: ReadonlySet<string> = new Set(),
): Once {
  const known = knownOf(base);
  const { home, whole } = homesIn(base);
  const own = ownFiles(base, files, refused);
  const lines = new Map([...own.keys()].map((f) => [f, linesIn(files.get(f))] as const));
  const slides = [...own].map(([file, doc]) => {
    const slide = doc.head?.anchor ?? "";
    return { slide, here: standsOf(doc, file, slide) };
  });
  const isPiece = (s: Stand): boolean => s.kind === "piece";
  const atHome = new Set(
    slides.flatMap(({ slide, here }) => here.filter((s) => isPiece(s) && home.get(s.anchor)?.slide === slide).map((s) => s.anchor)),
  );
  // A piece's own slide is read, or its file is deleted: where that file is refused whole, nothing on it goes.
  const read = new Set(slides.map((x) => x.slide));
  const goes = (s: Stand): boolean => !atHome.has(s.anchor) && (refused.size === 0 || read.has(home.get(s.anchor)?.slide ?? ""));
  const taken: Stand[] = [];
  const all = slides.flatMap(({ slide, here }) => {
    const others = here.filter((s) => isPiece(s) && home.get(s.anchor)?.slide !== slide);
    const copied = others.filter((s) => s.under === slide && whole.has(s.anchor) && (goes(s) || !cut.has(s.anchor)));
    taken.push(...copied);
    // Any other piece of another slide is named, with the lines under it, where it stands (elsewhere.ts).
    const away = others.filter((s) => !copied.includes(s) && !within(copied, s));
    return here.filter((s) => !away.includes(s) && !within(away, s));
  });
  const copies = copiesOf(all, taken, home, (s) => lines.get(s.file)?.[s.line - 1] ?? "");
  if (copies.length === 0) return { files, noted: [], copied: new Map(), pieces: new Map() };
  const copied = new Map<string, (string | null)[]>();
  for (const s of copies.filter((x) => x.kind === "cell")) {
    const key = cellsKey(s.file, s.line);
    const row = copied.get(key) ?? Array<string | null>(s.cell.of).fill(null);
    row[s.cell.at] = s.anchor;
    copied.set(key, row);
  }
  for (const s of copies) {
    const at = lines.get(s.file) ?? [];
    const line = at[s.line - 1] ?? "";
    if (s.kind !== "cell") {
      const drawn = known.bullets.get(s.anchor);
      // A line of a piece copied with it keeps its number; copied by itself, it is one more line of its list.
      at[s.line - 1] = wordsWithout(line, NUMBERED.test(drawn ?? "") && within(copies, s) ? undefined : drawn);
      unflag(at, s);
    }
  }
  for (const [key, row] of copied) {
    const s = copies.find((x) => x.kind === "cell" && cellsKey(x.file, x.line) === key);
    const at = lines.get(s?.file ?? "") ?? [];
    const n = (s?.line ?? 0) - 1;
    at[n] = rowWithout(at[n] ?? "", new Set(row.flatMap((a, k) => (a === null ? [] : [k]))));
  }
  const tops = copies.filter((s) => isPiece(s) && !within(copies, s));
  // The receipt's own line of a piece copied to another slide says whose copy it is.
  const noted = tops
    .filter((s) => !taken.includes(s))
    .map((s): Noted => ({
      at: { file: s.file, line: s.line },
      note: `{${s.anchor}} is the anchor of another line's piece: this line is read as a new piece's, without it`,
    }));
  const out = new Map(files);
  for (const [file, text] of lines) out.set(file, text.join("\n"));
  return { files: out, noted, copied, pieces: new Map(tops.map((s) => [cellsKey(s.file, s.line), s.anchor])) };
}
