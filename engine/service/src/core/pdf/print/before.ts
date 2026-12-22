// The line a new one follows on its page: where it stands, its side, and how far apart lines like it are.
import { displaySize, type PageModel, type PdfModel } from "../read/index.ts";
import type { Page } from "../words/page.ts";
import { sideOf, type Side } from "../words/side.ts";
import type { Role } from "./house.ts";
import { textArea } from "./place.ts";

export interface Before {
  readonly base: number;
  /** Where its first line starts and its last ends. */
  readonly from: number;
  readonly to: number;
  readonly size: number;
  readonly side: Side;
  readonly step: number | null;
  readonly role: Role;
  /** It said its side or place, which a line after it that says none keeps to. */
  readonly own: boolean;
}

/**
 * How far entries stand apart that are a line each, as the last of `level`, the lines of a block, and the one over
 * it; null where they are a paragraph's, which one ends at the text's side to run on in the next.
 */
function stepTo(p: Page, model: PdfModel, level: readonly number[], above: PageModel["blocks"][number] | undefined): number | null {
  const { page, lines } = p;
  const k = level.at(-1) ?? -1;
  const over = level.at(-2) ?? above?.lines.at(-1) ?? -1;
  const [line, before, at, up] = [page.lines[k], page.lines[over], lines.at[k], lines.at[over]];
  if (line === undefined || before === undefined || at === undefined || up === undefined || before.dir !== 0) return null;
  const size = Math.max(1, ...line.spans.map((s) => s.size));
  const step = line.base - before.base;
  const short = up.to < textArea(model, page).x1 - 4 * size;
  return short && Math.abs(up.from - at.from) < 2 && step > 0.9 * size && step < 3 * size ? step : null;
}

/** How far a paragraph's first line, of `level`, stands under the last of the one above it with the same left. */
function apart(p: Page, level: readonly number[], above: PageModel["blocks"][number] | undefined): number | null {
  const { page, lines } = p;
  const [a, b] = [above?.kind === "table" ? -1 : (above?.lines.at(-1) ?? -1), level[0] ?? -1];
  const [over, line, up, at] = [page.lines[a], page.lines[b], lines.at[above?.lines[0] ?? -1], lines.at[b]];
  if (over === undefined || line === undefined || up === undefined || at === undefined || over.dir !== 0) return null;
  const [was, size] = [over, line].map((l) => Math.max(1, ...l.spans.map((s) => s.size)));
  const step = line.base - over.base;
  return was === size && Math.abs(up.from - at.from) < 2 && step > 1.1 * (size ?? 1) && step < 4 * (size ?? 1) ? step : null;
}

/** The last line of the page's block `n`, or its line `row`, for a line after it; null at the page's start. */
export function beforeOf(p: Page, model: PdfModel, n: number | null, row: number | null): Before | null {
  const { page, lines } = p;
  const b = n === null ? undefined : page.blocks[n];
  const level = b?.lines.slice(0, row === null ? b.lines.length : Math.max(1, row + 1)).filter((i) => page.lines[i]?.dir === 0) ?? [];
  const [first, k] = [level[0], level.at(-1)];
  const line = k === undefined ? undefined : page.lines[k];
  const [start, end] = [lines.at[first ?? -1], lines.at[k ?? -1]];
  if (b === undefined || k === undefined || line === undefined || start === undefined || end === undefined) return null;
  const size = Math.max(1, ...line.spans.map((s) => s.size));
  const above = page.blocks[(n ?? 0) - 1];
  return {
    base: line.base,
    from: start.from,
    to: end.to,
    size,
    side: b.kind === "table" ? "left" : sideOf(lines, k, b.lines),
    own: false,
    role: roleOfBlock(p, n ?? 0),
    // A table's last row has its cells' room under it, and then the text's.
    step: b.kind === "table" ? 2.2 * size : (stepTo(p, model, level, above) ?? apart(p, level, above)),
  };
}

export function roleOfBlock(p: Page, n: number): Role {
  const kind = p.page.blocks[n]?.kind;
  return kind === "heading" ? (n === 0 ? "open" : "part") : kind === "list_item" ? "item" : "text";
}

/** How far down a page the file's text goes on pages of its size. */
export function footOf(model: PdfModel, page: PageModel): number {
  const { w, h } = displaySize(page);
  const same = model.pages.filter((q) => Math.abs(displaySize(q).w - w) < 1 && Math.abs(displaySize(q).h - h) < 1);
  const running = new Set(["header", "footer", "page_number", "form_area"]);
  return Math.max(textArea(model, page).bottom, ...same.flatMap((q) => q.blocks.flatMap((b) => (running.has(b.kind) ? [] : [b.rect.bottom]))));
}
