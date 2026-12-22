// Words that stand over a page's own, a form field's value or a text box typed on the page, put among the page's lines by
// their place: into the line they stand in ("Name: ____" with a value is "Name: Ada"), as a cell of a table, or as a line
// of their own under their label or the words above. The rest of the reading then takes them as printed words.
import type { Rect } from "@agentic-office/types";
import type { TextBlock, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import { leftward, turnedWords } from "./direction.ts";
import { charXs } from "./text.ts";

/** A page's lines and blocks as words are put among them. */
export interface PageEdit {
  lines: TextLine[];
  blocks: TextBlock[];
}

/** Where words stand: their box, and what is known of it. */
export interface Place {
  readonly rect: Rect;
  /** A box to tick, whose words may follow it. */
  readonly tick: boolean;
  /** Typed anywhere on the page, over printed words even: a field's place is blank but for a leader. */
  readonly loose: boolean;
}

const sizeOf = (l: TextLine | undefined): number => l?.spans[0]?.size ?? 10;

/** Where a value's first line stands in its box: the whole of a low box, the top of a high one. */
const rowOf = (r: Rect, size: number): Rect => (r.bottom - r.top > 2.4 * size ? { ...r, bottom: r.top + 1.8 * size } : r);

const inRow = (l: TextLine, row: Rect): boolean => {
  const shared = Math.min(l.rect.bottom, row.bottom) - Math.max(l.rect.top, row.top);
  return l.dir === 0 && shared >= 0.5 * Math.min(l.rect.bottom - l.rect.top, row.bottom - row.top);
};

/** Printed where an answer goes: a leader, or for a mark a box to tick. */
const LEADER = /[_.\u2026\u00b7]/u;
const BOX = /[\u2610\u25a1\u25a2\u25cb\u25ef\u274f\u2751]/u;

/** A line's characters with the middle of each across the page; null for a blank between its spans. */
function middles(line: TextLine): { readonly ch: string; readonly x: number | null }[] {
  const xs = charXs(line);
  return [...line.text].map((ch, k) => {
    const at = xs[k];
    return { ch, x: at == null ? null : (at[0] + at[1]) / 2 };
  });
}

/**
 * The line words typed anywhere go into: one with no words of its own under them, that they stand in or beside, or whose
 * words end with a colon at their left, as an answer's label does. Null for words typed over a line's own or apart from any.
 */
function looseLine(lines: readonly TextLine[], place: Place, row: Rect): TextLine | null {
  const bare = (ch: string): boolean => ch.trim() === "" || LEADER.test(ch) || (place.tick && BOX.test(ch));
  const free = (l: TextLine): boolean => middles(l).every(({ ch, x }) => x === null || x < row.x0 || x > row.x1 || bare(ch));
  const gap = (l: TextLine): number => Math.max(row.x0 - l.rect.x1, l.rect.x0 - row.x1);
  const [near, next] = [...lines].sort((a, b) => gap(a) - gap(b));
  if (near === undefined || !free(near)) return null;
  const labels = (l: TextLine): boolean => l.rect.x0 < row.x0 && (gap(l) <= 3 * sizeOf(l) || /:$/u.test(l.text));
  if (place.tick && near.rect.x1 > row.x1 && gap(near) <= 3 * sizeOf(near)) return near;
  return [near, next].find((l) => l !== undefined && labels(l) && free(l)) ?? null;
}

/** The line of a place's row its words go into: one that runs across it, its label's, or the nearest beside it. */
function rowLine(page: PageEdit, place: Place, row: Rect, labels: ReadonlySet<TextLine>): TextLine | null {
  const lines = page.lines.filter((l) => inRow(l, row));
  if (place.loose) return looseLine(lines, place, row);
  const across = lines.find((l) => l.rect.x0 < row.x0 && l.rect.x1 > row.x1);
  if (across !== undefined) return across;
  const gap = (l: TextLine): number => Math.max(row.x0 - l.rect.x1, l.rect.x0 - row.x1);
  const near = [...lines].sort((a, b) => gap(a) - gap(b));
  const own = near.find((l) => labels.has(l));
  if (own !== undefined) return own;
  // A label stands where its line starts from: at the right where its words run left.
  const left = (l: TextLine): boolean => (leftward(l.text, false) ? l.rect.x1 > row.x1 : l.rect.x0 < row.x0);
  const side = near.filter((l) => gap(l) <= 3 * sizeOf(l) && (place.tick || left(l)));
  return (place.tick ? side.find((l) => !left(l)) : undefined) ?? side[0] ?? null;
}

/** A value as a span of its box, set in the type of the words beside it and in the order a page draws it. */
function spanOf(value: string, r: Rect, by: TextSpan | undefined): TextSpan {
  const text = turnedWords(value);
  const size = by?.size ?? 10;
  const each = Math.min(0.5 * size, Math.max(1, r.x1 - r.x0 - 4) / text.length);
  const xs = Array.from({ length: text.length }, (_, k) => [r.x0 + 2 + k * each, r.x0 + 2 + (k + 1) * each]).flat();
  return {
    text,
    font: by?.font ?? null,
    size,
    bold: false,
    color: by?.color ?? "#000000",
    rect: { ...r, x0: r.x0 + 2, x1: r.x0 + 2 + text.length * each },
    chars: { first: -1, count: 0 },
    xs,
    rise: 0,
  };
}

/** A span without the characters `drop` names, cut at character `at` in two. */
function spanParts(s: TextSpan, drop: (k: number) => boolean, at: number): TextSpan[] {
  const part = (from: number, to: number): TextSpan[] => {
    const keep = Array.from({ length: to - from }, (_, k) => from + k).filter((k) => !drop(k));
    const text = keep.map((k) => s.text[k]).join("");
    return text === "" ? [] : [{ ...s, text, xs: keep.flatMap((k) => [s.xs[2 * k] ?? 0, s.xs[2 * k + 1] ?? 0]) }];
  };
  return [...part(0, at), ...part(at, s.text.length)];
}

/** From where to where a value's box reaches, with the whole of a leader it stands on: typed words may end before it does. */
function leaderUnder(chars: readonly { readonly ch: string; readonly x: number | null }[], r: Rect): [number, number] {
  let [from, to] = [r.x0 - 3, r.x1 + 3];
  let run: number[] = [];
  for (const c of [...chars, { ch: "", x: null }]) {
    if (c.x !== null && LEADER.test(c.ch)) {
      run.push(c.x);
      continue;
    }
    if (run.length >= 3 && run.some((x) => x >= r.x0 - 3 && x <= r.x1 + 3)) [from, to] = [Math.min(from, ...run), Math.max(to, ...run)];
    run = [];
  }
  return [from, to];
}

/** A line with a value in its place among the line's words, the leader printed under it ("____", ".....") taken off. */
function withValue(line: TextLine, value: TextSpan, r: Rect, tick: boolean): TextLine {
  const start = value.rect.x0;
  const chars = middles(line);
  const [from, to] = leaderUnder(chars, r);
  const under = (x: number | null): boolean => x !== null && x >= from && x <= to;
  const run = chars.filter((c) => LEADER.test(c.ch) && under(c.x)).length >= 3;
  const lead = (ch: string, x: number | null): boolean => under(x) && ((run && LEADER.test(ch)) || (tick && BOX.test(ch)));
  const side = (k: number): number => chars[k]?.x ?? chars[k - 1]?.x ?? 0;
  const before = chars.filter((c, k) => !lead(c.ch, c.x) && side(k) < start).map((c) => c.ch).join("").trimEnd();
  const after = chars.filter((c, k) => !lead(c.ch, c.x) && side(k) >= start).map((c) => c.ch).join("").trimStart();
  const close = /^[,.;:!?)\]]/u.test(after);
  const spans = line.spans.flatMap((s) => {
    const x = (k: number): number => ((s.xs[2 * k] ?? 0) + (s.xs[2 * k + 1] ?? 0)) / 2;
    const at = Array.from({ length: s.text.length }, (_, k) => k).filter((k) => x(k) < start).length;
    return spanParts(s, (k) => lead(s.text[k] ?? "", x(k)), at).map((p) => ({ p, right: (p.xs[0] ?? 0) >= start }));
  });
  return {
    ...line,
    text: `${before}${before === "" ? "" : " "}${value.text}${after === "" || close ? "" : " "}${after}`,
    spans: [...spans.flatMap((s) => (s.right ? [] : [s.p])), value, ...spans.flatMap((s) => (s.right ? [s.p] : []))],
    rect: { ...line.rect, x0: Math.min(line.rect.x0, value.rect.x0), x1: Math.max(line.rect.x1, value.rect.x1) },
    covered: [],
  };
}

/** Lines of their own for a value, each typed line one, from the top of its box. */
function ownLines(text: string, r: Rect, by: TextLine | undefined, base: number | null): TextLine[] {
  const size = sizeOf(by);
  const typed = text.split(/\r\n|\r|\n/u).map((t) => t.trim()).filter((t) => t !== "");
  const row = rowOf(r, size);
  const first = base ?? (row === r ? (r.top + r.bottom) / 2 + 0.35 * size : r.top + 1.2 * size);
  return typed.map((t, k) => {
    const at = first + k * 1.2 * size;
    const box = { ...r, top: at - 0.75 * size, bottom: at + 0.2 * size };
    const span = spanOf(t, box, by?.spans[0]);
    return { rect: span.rect, base: at, dir: 0, invisible: false, spans: [span], text: t, covered: [] };
  });
}

/** The last line over a place, those typed over with it: in its own column, or on any side where that is far above. */
function lineOver(page: PageEdit, place: Place): TextLine | undefined {
  const { rect: r, loose } = place;
  const middle = (r.top + r.bottom) / 2;
  const over = page.lines
    .filter((l) => l.dir === 0 && ((l.rect.top + l.rect.bottom) / 2 <= middle || (loose && inRow(l, rowOf(r, sizeOf(l))))))
    .sort((a, b) => b.rect.bottom - a.rect.bottom);
  const beside = over.find((l) => l.rect.x0 < r.x1 && l.rect.x1 > r.x0);
  const last = over[0];
  const far = loose && beside !== undefined && last !== undefined && last.rect.bottom - beside.rect.bottom > 2 * sizeOf(last);
  return far ? last : (beside ?? last);
}

/** A value's lines as a paragraph after the line above it: its label, or the last words over its place. */
function putUnder(page: PageEdit, added: readonly TextLine[], place: Place, labels: ReadonlySet<TextLine>): boolean {
  const over = (l: TextLine): boolean => l.dir === 0 && l.rect.top + l.rect.bottom <= place.rect.top + place.rect.bottom;
  const label = page.lines.filter((l) => labels.has(l) && over(l)).sort((a, b) => b.rect.bottom - a.rect.bottom)[0];
  const above = label ?? lineOver(page, place);
  const line = above ?? page.lines[0];
  const k = page.blocks.findIndex((b) => b.lines.some((i) => page.lines[i] === line));
  const block = page.blocks[k];
  if (line === undefined || block === undefined) return false;
  const at = block.lines.findIndex((i) => page.lines[i] === line) + (above === undefined ? 0 : 1);
  const from = page.lines.length;
  page.lines.push(...added);
  const own: TextBlock = { ...block, kind: "paragraph", tag: null, fields: [], lines: added.map((_, j) => from + j) };
  const parts = [{ ...block, lines: block.lines.slice(0, at) }, own, { ...block, lines: block.lines.slice(at) }];
  page.blocks.splice(k, 1, ...parts.filter((b) => b.lines.length > 0));
  return true;
}

/** Words put on their page: into their row's line, as a cell of a table, or under their label; false for a page with none. */
export function put(page: PageEdit, place: Place, text: string, labels: ReadonlySet<TextLine>): boolean {
  const near = [...labels][0] ?? page.lines[0];
  const row = rowOf(place.rect, sizeOf(near));
  const [cx, cy] = [(row.x0 + row.x1) / 2, (row.top + row.bottom) / 2];
  const level = page.lines.find((l) => inRow(l, row));
  const table = page.blocks.findIndex((b) => {
    const [top, bottom] = [b.rect.top - 2, b.rect.bottom + 2];
    return b.kind === "table" && cy >= top && cy <= bottom && cx >= b.rect.x0 && cx <= b.rect.x1;
  });
  const cell = page.blocks[table];
  if (cell !== undefined) {
    const added = ownLines(text, place.rect, level ?? near, level?.base ?? null);
    page.blocks[table] = { ...cell, lines: [...cell.lines, ...added.map((_, k) => page.lines.length + k)] };
    page.lines.push(...added);
    return true;
  }
  const line = /[\r\n]/u.test(text) ? null : rowLine(page, place, row, labels);
  if (line === null) return putUnder(page, ownLines(text, place.rect, near, null), place, labels);
  const k = page.lines.indexOf(line);
  page.lines[k] = withValue(line, spanOf(text, { ...place.rect, top: line.rect.top, bottom: line.rect.bottom }, line.spans[0]), place.rect, place.tick);
  return true;
}
