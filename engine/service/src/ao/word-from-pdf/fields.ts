// The values a PDF form's fields hold, as words of its pages: each put into the line its field stands in, by its place
// ("Name: ____" with a value is "Name: Ada"), or a line of its own under its label; a box to tick as a sign, ticked or
// not. The rest of the reading then takes them as printed words. A Word file has no field to fill for them.
import type { FieldModel, WidgetModel } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { drawnValue } from "../../core/pdf/projection/shown.ts";
import type { PageModel, PdfModel, TextBlock, TextLine, TextSpan } from "../../core/pdf/read/index.ts";
import { leftward, turnedWords } from "./direction.ts";
import { charXs } from "./text.ts";
import type { FormSaid } from "./types.ts";

/** A box to tick as a person draws it in words. */
const TICKED = "\u2612";
const NOT_TICKED = "\u2610";

interface PageEdit {
  lines: TextLine[];
  blocks: TextBlock[];
}

const isBox = (f: FieldModel): boolean => f.kind === "checkbox" || f.kind === "radio";
const nameOf = (f: FieldModel): string => (f.label.text === null ? (f.tooltip ?? f.fullName) : turnedWords(f.label.text)).replace(/\s*:$/u, "");

/** The words a field shows in one of its places; null for none, as an empty field or a button. */
function shownIn(f: FieldModel, w: WidgetModel): string | null {
  const v = f.value;
  if (isBox(f)) return v.v === "state" && v.on && (w.onState === null || w.onState === v.state) ? TICKED : NOT_TICKED;
  if (v.v === "text") return v.text.trim() === "" ? null : drawnValue(v.text, f.format).text.trim();
  if (v.v !== "chosen" || v.exports.length === 0) return null;
  return v.exports.map((e) => f.choices.find((c) => c.export === e)?.shown ?? e).join(", ");
}

const sizeOf = (l: TextLine | undefined): number => l?.spans[0]?.size ?? 10;

/** Where a value's first line stands in its box: the whole of a low box, the top of a high one. */
const rowOf = (r: Rect, size: number): Rect => (r.bottom - r.top > 2.4 * size ? { ...r, bottom: r.top + 1.8 * size } : r);

const inRow = (l: TextLine, row: Rect): boolean => {
  const shared = Math.min(l.rect.bottom, row.bottom) - Math.max(l.rect.top, row.top);
  return l.dir === 0 && shared >= 0.5 * Math.min(l.rect.bottom - l.rect.top, row.bottom - row.top);
};

/** The line of a field's row its value goes into: one that runs across it, its label's, or the nearest beside it. */
function rowLine(page: PageEdit, f: FieldModel, row: Rect, labels: ReadonlySet<TextLine>): TextLine | null {
  const lines = page.lines.filter((l) => inRow(l, row));
  const across = lines.find((l) => l.rect.x0 < row.x0 && l.rect.x1 > row.x1);
  if (across !== undefined) return across;
  const gap = (l: TextLine): number => Math.max(row.x0 - l.rect.x1, l.rect.x0 - row.x1);
  const near = [...lines].sort((a, b) => gap(a) - gap(b));
  const own = near.find((l) => labels.has(l));
  if (own !== undefined) return own;
  // A label stands where its line starts from: at the right where its words run left.
  const left = (l: TextLine): boolean => (leftward(l.text, false) ? l.rect.x1 > row.x1 : l.rect.x0 < row.x0);
  const side = near.filter((l) => gap(l) <= 3 * sizeOf(l) && (isBox(f) || left(l)));
  return (isBox(f) ? side.find((l) => !left(l)) : undefined) ?? side[0] ?? null;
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

const LEADER = /[_.\u2026\u00b7]/u;

/** A span without the characters `drop` names, cut at character `at` in two. */
function spanParts(s: TextSpan, drop: (k: number) => boolean, at: number): TextSpan[] {
  const part = (from: number, to: number): TextSpan[] => {
    const keep = Array.from({ length: to - from }, (_, k) => from + k).filter((k) => !drop(k));
    const text = keep.map((k) => s.text[k]).join("");
    return text === "" ? [] : [{ ...s, text, xs: keep.flatMap((k) => [s.xs[2 * k] ?? 0, s.xs[2 * k + 1] ?? 0]) }];
  };
  return [...part(0, at), ...part(at, s.text.length)];
}

/** A line with a value in its place among the line's words, the leader printed under it ("____", ".....") taken off. */
function withValue(line: TextLine, value: TextSpan, r: Rect): TextLine {
  const xs = charXs(line);
  const mid = (x: readonly [number, number] | null | undefined): number | null => (x == null ? null : (x[0] + x[1]) / 2);
  const start = value.rect.x0;
  const leads = (ch: string, x: number | null): boolean => LEADER.test(ch) && x !== null && x >= r.x0 - 3 && x <= r.x1 + 3;
  const chars = [...line.text].map((ch, k) => ({ ch, x: mid(xs[k]) }));
  const run = chars.filter((c) => leads(c.ch, c.x)).length >= 3;
  const lead = (ch: string, x: number | null): boolean => run && leads(ch, x);
  const before = chars.filter((c, k) => !lead(c.ch, c.x) && (c.x ?? mid(xs[k - 1]) ?? 0) < start).map((c) => c.ch).join("").trimEnd();
  const after = chars.filter((c, k) => !lead(c.ch, c.x) && (c.x ?? mid(xs[k - 1]) ?? 0) >= start).map((c) => c.ch).join("").trimStart();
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

/** A value's lines as a paragraph after the line above it: its label, or the last words over its place. */
function putUnder(page: PageEdit, added: readonly TextLine[], r: Rect, labels: ReadonlySet<TextLine>): boolean {
  const over = page.lines
    .filter((l) => l.dir === 0 && (l.rect.top + l.rect.bottom) / 2 <= (r.top + r.bottom) / 2)
    .sort((a, b) => b.rect.bottom - a.rect.bottom);
  const beside = (l: TextLine): boolean => l.rect.x0 < r.x1 && l.rect.x1 > r.x0;
  const line = over.find((l) => labels.has(l)) ?? over.find(beside) ?? over[0] ?? page.lines[0];
  const k = page.blocks.findIndex((b) => b.lines.some((i) => page.lines[i] === line));
  const block = page.blocks[k];
  if (line === undefined || block === undefined) return false;
  const at = block.lines.findIndex((i) => page.lines[i] === line) + (over.includes(line) ? 1 : 0);
  const from = page.lines.length;
  page.lines.push(...added);
  const own: TextBlock = { ...block, kind: "paragraph", tag: null, fields: [], lines: added.map((_, j) => from + j) };
  const parts = [{ ...block, lines: block.lines.slice(0, at) }, own, { ...block, lines: block.lines.slice(at) }];
  page.blocks.splice(k, 1, ...parts.filter((b) => b.lines.length > 0));
  return true;
}

/** One value put on its page: into its row's line, as a cell of a table, or under its label. */
function put(page: PageEdit, f: FieldModel, w: WidgetModel, text: string, labels: ReadonlySet<TextLine>): boolean {
  const near = [...labels][0] ?? page.lines[0];
  const row = rowOf(w.rect, sizeOf(near));
  const [cx, cy] = [(row.x0 + row.x1) / 2, (row.top + row.bottom) / 2];
  const level = page.lines.find((l) => inRow(l, row));
  const table = page.blocks.findIndex((b) => {
    const [top, bottom] = [b.rect.top - 2, b.rect.bottom + 2];
    return b.kind === "table" && cy >= top && cy <= bottom && cx >= b.rect.x0 && cx <= b.rect.x1;
  });
  const cell = page.blocks[table];
  if (cell !== undefined) {
    const added = ownLines(text, w.rect, level ?? near, level?.base ?? null);
    page.blocks[table] = { ...cell, lines: [...cell.lines, ...added.map((_, k) => page.lines.length + k)] };
    page.lines.push(...added);
    return true;
  }
  const line = /[\r\n]/u.test(text) ? null : rowLine(page, f, row, labels);
  if (line === null) return putUnder(page, ownLines(text, w.rect, near, null), w.rect, labels);
  const k = page.lines.indexOf(line);
  page.lines[k] = withValue(line, spanOf(text, { ...w.rect, top: line.rect.top, bottom: line.rect.bottom }, line.spans[0]), w.rect);
  return true;
}

/** The lines a page's label finder used for a field, in the page's edit as it stands. */
const labelsOf = (page: PageModel, edit: PageEdit, f: FieldModel): Set<TextLine> =>
  new Set(page.labelLines.flatMap((l) => (l.fields.includes(f.anchor) ? (edit.lines[l.line] ?? []) : [])));

/** A PDF's model with its form's values as words of its pages, and what the receipt says of them; null for no form. */
export function withValues(model: PdfModel): { readonly model: PdfModel; readonly form: FormSaid | null } {
  const fields = (model.form?.fields ?? []).filter((f) => f.kind !== "push_button" && f.kind !== "signature");
  if (fields.length === 0) return { model, form: null };
  const edits = model.pages.map((p): PageEdit => ({ lines: [...p.lines], blocks: [...p.blocks] }));
  const unplaced: { name: string; value: string; page: number }[] = [];
  const words: { page: number; text: string }[] = [];
  let [values, boxes] = [0, 0];
  for (const f of fields)
    for (const w of f.widgets) {
      const text = shownIn(f, w);
      const n = model.pages.findIndex((p) => p.key === w.page);
      const [page, edit] = [model.pages[n], edits[n]];
      if (text === null || (text === NOT_TICKED && w.visible !== "yes")) continue;
      const placed =
        page !== undefined && edit !== undefined && w.visible === "yes" && page.text !== "scanned" &&
        put(edit, f, w, text, labelsOf(page, edit, f));
      if (placed) words.push({ page: n + 1, text });
      if (!placed) unplaced.push({ name: nameOf(f), value: text === TICKED ? "ticked" : text, page: n + 1 });
      else if (isBox(f)) boxes += 1;
      else values += 1;
    }
  const empty = fields.filter((f) => !isBox(f) && f.widgets.every((w) => shownIn(f, w) === null)).map(nameOf);
  const pages = model.pages.map((p, k) => ({ ...p, ...edits[k] }));
  return { model: { ...model, pages }, form: { values, boxes, words, empty, unplaced } };
}
