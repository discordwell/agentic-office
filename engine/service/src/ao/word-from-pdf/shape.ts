// The units of a PDF's pages (read.ts) as the blocks of a Word file. A heading's level is its tag's where the file is
// tagged (H1 to H6, deeper than 3 as 3), else its bookmark's depth, else its face's rank among the headings' faces;
// a first heading larger than every other, with no bookmark, is the title. An item's level is its marker's place among
// the markers of its run of items, left to right. A paragraph a page's or a column's end cuts goes on into the next
// page's or column's first; a text unit's lines ended short by hand part into paragraphs of their own (breaks.ts).
import type { InlineToken } from "@agentic-office/contracts";
import type { OutlineItem } from "@agentic-office/contracts";
import type { PdfModel, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import { cellsOf, columnEdge, linesApart, turned } from "./breaks.ts";
import type { Unit } from "./read.ts";
import { faceReader, joined, mainFace, plainText, unitTokens } from "./text.ts";
import type { Face, HeadingLevel, WordBlock } from "./types.ts";

export interface Shaped {
  readonly blocks: readonly WordBlock[];
  readonly body: Face | null;
  readonly title: Face | null;
  readonly headings: ReadonlyMap<HeadingLevel, Face>;
  /** Body text's baseline pitch over its size, and the space between its paragraphs in points; null unmeasured. */
  readonly pitch: number | null;
  readonly after: number | null;
  readonly tables: readonly { readonly page: number; readonly rows: number }[];
}

const norm = (s: string): string => s.toLowerCase().replace(/\s+/gu, " ").trim();

/** Each bookmark's title by its depth from 1. */
function bookmarkDepths(items: readonly OutlineItem[], depth = 1, out = new Map<string, number>()) {
  for (const i of items) {
    if (!out.has(norm(i.title))) out.set(norm(i.title), depth);
    bookmarkDepths(i.children, depth + 1, out);
  }
  return out;
}

const capped = (n: number): HeadingLevel => (n <= 1 ? 1 : n === 2 ? 2 : 3);
const faceKey = (f: Face | null): string => (f === null ? "" : `${f.size}|${f.bold}`);

/** Each heading unit's level, or "title"; by tag, bookmark, then face. */
function headingLevels(
  units: readonly Unit[],
  model: PdfModel,
  face: (s: TextSpan) => Face,
): Map<Unit, HeadingLevel | "title"> {
  const depths = bookmarkDepths(model.outline);
  const heads = units.filter((u) => u.k === "heading");
  const faceOf = (u: Unit): Face | null => mainFace(u.lines, face);
  const out = new Map<Unit, HeadingLevel | "title">();
  for (const u of heads) {
    const tag = /^H([1-6])$/u.exec(u.tag ?? "")?.[1];
    const depth = depths.get(norm(u.lines.map((l) => l.text).join(" ")));
    if (u.tag === "Title") out.set(u, "title");
    else if (tag !== undefined) out.set(u, capped(Number(tag)));
    else if (depth !== undefined) out.set(u, capped(depth));
  }
  const first = units[0];
  const sizeOf = (u: Unit): number => faceOf(u)?.size ?? 0;
  if (first?.k === "heading" && first.page === 1 && !out.has(first)) {
    const others = heads.filter((u) => u !== first).map(sizeOf);
    if (others.every((s) => s < sizeOf(first))) out.set(first, "title");
  }
  // The rest by face: one a leveled heading shares, else its rank among the faces left, largest first.
  const known = new Map<string, HeadingLevel>();
  for (const [u, l] of out) if (l !== "title" && !known.has(faceKey(faceOf(u)))) known.set(faceKey(faceOf(u)), l);
  const left = heads.filter((u) => !out.has(u));
  const ranks = [...new Set(left.map((u) => faceKey(faceOf(u))))]
    .filter((k) => !known.has(k))
    .sort((a, b) => Number(b.split("|")[0]) - Number(a.split("|")[0]) || (b > a ? 1 : -1));
  const shift = known.size === 0 ? 0 : Math.max(...known.values());
  for (const u of left) {
    const k = faceKey(faceOf(u));
    out.set(u, known.get(k) ?? capped(shift + ranks.indexOf(k) + 1));
  }
  return out;
}

/** Each item unit's level: its marker's place, left to right, among its run's markers (4 pt apart or more). */
function itemLevels(units: readonly Unit[]): Map<Unit, number> {
  const out = new Map<Unit, number>();
  let run: Unit[] = [];
  const close = (): void => {
    const xs: number[] = [];
    for (const x of run.map((u) => u.marker?.x0 ?? 0).sort((a, b) => a - b))
      if (xs.length === 0 || x - (xs.at(-1) ?? 0) > 4) xs.push(x);
    for (const u of run) {
      const x = u.marker?.x0 ?? 0;
      out.set(u, Math.min(9, xs.findLastIndex((p) => x >= p - 4) + 1));
    }
    run = [];
  };
  for (const u of units) {
    if (u.k === "item") run.push(u);
    else close();
  }
  close();
  return out;
}

/** A table unit's rows: its lines grouped by baseline, each row's cells left to right. */
function rowsOf(lines: readonly TextLine[]): string[][] {
  const rows: TextLine[][] = [];
  for (const l of [...lines].sort((a, b) => a.base - b.base)) {
    const row = rows.at(-1);
    const head = row?.[0];
    if (row !== undefined && head !== undefined && Math.abs(head.base - l.base) <= 2) row.push(l);
    else rows.push([l]);
  }
  return rows.map((r) => r.sort((a, b) => a.rect.x0 - b.rect.x0).flatMap(cellsOf));
}

const median = (xs: readonly number[]): number | null => {
  const s = [...xs].sort((a, b) => a - b);
  return s.length === 0 ? null : (s[Math.floor(s.length / 2)] ?? null);
};

/** Body text's pitch over size, and the space its paragraphs leave between them, from its text units. */
function spacingOf(units: readonly Unit[], body: Face | null): { pitch: number | null; after: number | null } {
  if (body === null) return { pitch: null, after: null };
  const steps = units
    .filter((u) => u.k === "text")
    .flatMap((u) => u.lines.slice(1).map((l, k) => l.base - (u.lines[k]?.base ?? l.base)));
  const step = median(steps.filter((s) => s > 0 && s < 3 * body.size));
  const gaps: number[] = [];
  units.forEach((u, k) => {
    const next = units[k + 1];
    const last = u.lines.at(-1);
    const first = next?.lines[0];
    if (u.k !== "text" || next?.k !== "text" || next.page !== u.page || !last || !first) return;
    if (step !== null) gaps.push(first.base - last.base - step);
  });
  const after = median(gaps.filter((g) => g >= 0 && g < 3 * body.size));
  return {
    pitch: step === null ? null : Math.round((step / body.size) * 100) / 100,
    after: after === null ? null : Math.round(after * 2) / 2,
  };
}

type Paragraph = Extract<WordBlock, { k: "paragraph" }>;

const ENDS = /[.!?:;…]["'”’)\]]*$/u;

/** A paragraph a page's or column's end cuts: not ended where the reading turns, or the next goes on in lower case. */
function goesOn(a: WordBlock | undefined, b: WordBlock): boolean {
  if (a?.k !== "paragraph" || b.k !== "paragraph" || a.tight === true) return false;
  return !ENDS.test(plainText(a.text)) || /^\p{Ll}/u.test(plainText(b.text));
}

export function shapeUnits(units: readonly Unit[], model: PdfModel): Shaped {
  const face = faceReader(model);
  const bodyUnits = units.filter((u) => u.k === "text" || u.k === "item");
  const body = mainFace(
    bodyUnits.flatMap((u) => u.lines),
    face,
  );
  const levels = headingLevels(units, model, face);
  const items = itemLevels(units);
  const blocks: WordBlock[] = [];
  const headings = new Map<HeadingLevel, Face>();
  let title: Face | null = null;
  const tables: { page: number; rows: number }[] = [];
  units.forEach((u, k) => {
    const own = mainFace(u.lines, face) ?? body;
    if (own === null) return;
    if (u.k === "heading") {
      const level = levels.get(u) ?? 1;
      const text = unitTokens(u.lines, 0, own, face);
      if (level === "title") title ??= own;
      else if (!headings.has(level)) headings.set(level, own);
      blocks.push(level === "title" ? { k: "title", page: u.page, text } : { k: "heading", page: u.page, level, text });
      return;
    }
    if (u.k === "table") {
      const rows = rowsOf(u.lines);
      tables.push({ page: u.page, rows: rows.length });
      for (const cells of rows) blocks.push({ k: "row", page: u.page, cells });
      return;
    }
    if (u.k === "item" && u.marker !== null) {
      const text = unitTokens(u.lines, u.marker.cut, body ?? own, face);
      const level = items.get(u) ?? 1;
      blocks.push({ k: "item", page: u.page, list: u.marker.kind, level, label: u.marker.text, text });
      return;
    }
    const page = model.pages[u.page - 1];
    const first = u.lines[0];
    const edge = page === undefined || first === undefined ? Infinity : columnEdge(page, first);
    const pieces = linesApart(u.lines, edge).map(
      (p): Paragraph => ({
        k: "paragraph",
        page: u.page,
        text: unitTokens(p.lines, 0, body ?? own, face),
        ...(p.tight ? { tight: true as const } : {}),
      }),
    );
    const [head, ...rest] = pieces;
    const last = blocks.at(-1);
    const before = units[k - 1];
    const cut = last?.k === "paragraph" && before !== undefined && turned(before, u);
    if (head !== undefined && cut && goesOn(last, head))
      blocks[blocks.length - 1] = { ...head, page: last.page, text: joined(last.text, head.text) };
    else if (head !== undefined) blocks.push(head);
    blocks.push(...rest);
  });
  return { blocks, body, title, headings, ...spacingOf(units, body), tables };
}
