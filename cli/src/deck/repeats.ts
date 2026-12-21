// Lines copied with their anchors. An anchor names one unit, so of the lines that hold it one is that unit and every
// other is a new line of its words, read without the anchor before anything compares the files. The unit's own line is
// one under its own piece, as the folder shows it where any is so, else the first. A piece's line copied on its slide is
// read as new with every line under it, and a row's or a column's cells keep, beside the text, whose look they copy. A
// line of another slide's piece, and a new or a copied slide's file, are left to their own readings.
import { parseSlide, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { BULLET } from "./diff-paras.ts";
import { knownOf, type DeckBase } from "./folder.ts";

/** The cells a row line's cells were copied from, by `cellsKey`: one a cell, null for one typed with no anchor. */
export type CopiedCells = ReadonlyMap<string, readonly (string | null)[]>;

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
function ownFiles(base: DeckBase, files: ReadonlyMap<string, string>, refused: ReadonlySet<string>): Map<string, SlideDoc> {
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

/** The places whose anchor another line is the unit of, or that stand under such a piece's. */
function copiesOf(
  stands: readonly Stand[],
  home: ReadonlyMap<string, Home>,
  textAt: (s: Stand) => string,
): Stand[] {
  const at = new Map<string, Stand[]>();
  for (const s of stands) at.set(s.anchor, [...(at.get(s.anchor) ?? []), s]);
  if (at.size === stands.length) return [];
  const out: Stand[] = [];
  const rank = (s: Stand, h: Home): number => (h.under === s.under ? 2 : 0) + (h.shown === textAt(s) ? 1 : 0);
  // A piece comes before what stands under it, so its copies' lines are known when theirs are read.
  for (const [anchor, h] of home) {
    const all = at.get(anchor) ?? [];
    const free = all.filter((s) => !within(out, s));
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
}

/** The agent's files with each anchor on one line, its unit's; `refused`, the files no line of which is written. */
export function onceEach(base: DeckBase, files: ReadonlyMap<string, string>, refused: ReadonlySet<string>): Once {
  const known = knownOf(base);
  const home = new Map<string, Home>();
  for (const s of base.slides) {
    const text = base.files[s.file] ?? "";
    for (const x of standsOf(parseSlide(text, known, base.layouts), s.file, s.anchor))
      home.set(x.anchor, { under: x.under, slide: s.anchor, shown: linesIn(text)[x.line - 1] ?? "" });
  }
  const own = ownFiles(base, files, refused);
  const lines = new Map([...own.keys()].map((f) => [f, linesIn(files.get(f))] as const));
  const all = [...own].flatMap(([file, doc]) => {
    const slide = doc.head?.anchor ?? "";
    const here = standsOf(doc, file, slide);
    // A piece of another slide is named, with the lines under it, where it stands (elsewhere.ts).
    const away = here.filter((s) => s.kind === "piece" && home.get(s.anchor)?.slide !== slide);
    return here.filter((s) => !away.includes(s) && !within(away, s));
  });
  const copies = copiesOf(all, home, (s) => lines.get(s.file)?.[s.line - 1] ?? "");
  if (copies.length === 0) return { files, noted: [], copied: new Map() };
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
      at[s.line - 1] = wordsWithout(line, known.bullets.get(s.anchor));
      unflag(at, s);
    }
  }
  for (const [key, row] of copied) {
    const s = copies.find((x) => x.kind === "cell" && cellsKey(x.file, x.line) === key);
    const at = lines.get(s?.file ?? "") ?? [];
    const n = (s?.line ?? 0) - 1;
    at[n] = rowWithout(at[n] ?? "", new Set(row.flatMap((a, k) => (a === null ? [] : [k]))));
  }
  const noted = copies
    .filter((s) => s.kind === "piece" && !within(copies, s))
    .map((s): Noted => ({
      at: { file: s.file, line: s.line },
      note: `{${s.anchor}} is the anchor of another line's piece: this line is read as a new piece's, without it`,
    }));
  const out = new Map(files);
  for (const [file, text] of lines) out.set(file, text.join("\n"));
  return { files: out, noted, copied };
}
