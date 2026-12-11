// A page as the views print it: its line, then its text blocks with anchors in reading order. fb folds the lines the
// form view prints into the page's one form area block (fold.ts) and keeps each block's other lines under its
// anchor; plain prints every block as the reader found it. A scan prints no text.
import type { PageView, PdfViewSwitches } from "@agentic-office/contracts";
import type { AnchorId, Rect } from "@agentic-office/types";
import { placeNamed } from "../notes/names.ts";
import type { PageModel, PdfModel, TextBlock, TextLine } from "../read/index.ts";
import { boxWords, coveredIn } from "./boxes.ts";
import { foldOf, keptLines } from "./fold.ts";

type Block = PageView["blocks"][number];
const FIFTHS = ["top", "upper", "middle", "lower", "bottom"] as const;

/** The page's height in display space, after /Rotate. */
export function pageHeight(p: PageModel): number {
  const [x0, y0, x1, y1] = p.boxes.crop;
  return p.rotate % 180 === 0 ? Math.abs(y1 - y0) : Math.abs(x1 - x0);
}

/** "top", or "top to lower": the fifths of the page that hold a block's top and bottom edges. */
export function placeOf(r: Rect, height: number): string {
  const fifth = (y: number): string =>
    FIFTHS[Math.max(0, Math.min(4, Math.floor((5 * y) / Math.max(height, 1))))] ?? "bottom";
  const [a, b] = [fifth(r.top), fifth(r.bottom)];
  return a === b ? a : `${a} to ${b}`;
}

/** A line's text from its spans; a gap between two spans with no blank at their edge reads as one. */
export function lineText(l: TextLine): string {
  let out = "";
  l.spans.forEach((s, i) => {
    const prev = l.spans[i - 1];
    const gap = prev !== undefined && s.rect.x0 - prev.rect.x1 > 0.2 * prev.size;
    if (gap && !/\s$/u.test(out) && !/^\s/u.test(s.text)) out += " ";
    out += s.text;
  });
  return out.replace(/\s+/gu, " ").trim();
}

/** A table block's rows, by lines whose tops sit within a third of a line of each other, cells left to right. */
function tableOf(lines: readonly TextLine[]): { rows: string[][]; columns: number } {
  const rows: TextLine[][] = [];
  for (const l of [...lines].sort((a, b) => a.rect.top - b.rect.top)) {
    const row = rows.at(-1);
    const first = row?.[0];
    const tol = (first === undefined ? 0 : first.rect.bottom - first.rect.top) / 3;
    if (row !== undefined && first !== undefined && Math.abs(l.rect.top - first.rect.top) <= tol)
      row.push(l);
    else rows.push([l]);
  }
  const cells = rows.map((r) => [...r].sort((a, b) => a.rect.x0 - b.rect.x0).map(lineText));
  return { rows: cells, columns: Math.max(1, ...cells.map((c) => c.length)) };
}

const union = (rs: readonly Rect[]): Rect => ({
  x0: Math.min(...rs.map((r) => r.x0)),
  top: Math.min(...rs.map((r) => r.top)),
  x1: Math.max(...rs.map((r) => r.x1)),
  bottom: Math.max(...rs.map((r) => r.bottom)),
});

/** A block as a view prints it, from the lines it keeps: all of them, or in fb those its form area did not fold. */
function blockView(page: PageModel, b: TextBlock, kept: readonly number[] = b.lines): Block {
  const lines = kept.flatMap((i) => page.lines[i] ?? []);
  const whole = kept.length === b.lines.length;
  const table = b.kind === "table" && lines.length > 0 ? tableOf(lines) : null;
  const text =
    table !== null
      ? table.rows.map((r) => r.join(" | ")).join(" · ")
      : b.kind === "heading"
        ? lines
            .map(lineText)
            .filter((t) => t !== "")
            .join(" · ")
        : whole
          ? b.text
          : lines
              .map((l) => l.text)
              .filter((t) => t !== "")
              .join(" ");
  const labelled = new Set(
    page.labelLines.filter((l) => kept.includes(l.line)).flatMap((l) => l.fields),
  );
  return {
    anchor: b.anchor,
    kind: b.kind,
    tag: b.tag,
    place: placeOf(
      whole || lines.length === 0 ? b.rect : union(lines.map((l) => l.rect)),
      pageHeight(page),
    ),
    table: table === null ? null : { rows: table.rows.length, columns: table.columns },
    text,
    fields: whole ? b.fields.length : labelled.size,
    covered: coveredIn(text, lines),
  };
}

/** fb's blocks of a page: each block's lines the fold kept, and the form area where the first folded line stood. */
function folded(model: PdfModel, index: number, area: AnchorId): Block[] {
  const page = model.pages[index];
  if (page === undefined) return [];
  const fold = foldOf(model, index);
  const fields = page.widgets.length;
  const formArea: Block = {
    anchor: area,
    kind: "form_area",
    tag: null,
    place: fold.rects.length === 0 ? "top" : placeOf(union(fold.rects), pageHeight(page)),
    table: null,
    text: [...fold.titles, `${fields} ${fields === 1 ? "field" : "fields"}`].join(" · "),
    fields,
    covered: [],
  };
  const views: Block[] = [];
  let at = -1;
  for (const b of page.blocks) {
    const kept = keptLines(b, fold);
    // The form area stands before a block whose first line folds, after one whose later lines do.
    if (at < 0 && kept.length < b.lines.length && fold.lines.has(b.lines[0] ?? -1))
      at = views.length;
    if (kept.length > 0) views.push(blockView(page, b, kept));
    if (at < 0 && kept.length < b.lines.length) at = views.length;
  }
  if (at < 0) {
    // Nothing folded: the form area stands above the first block below its widgets' top.
    const top = fold.rects.length === 0 ? Number.POSITIVE_INFINITY : union(fold.rects).top;
    const below = page.blocks.findIndex((b) => b.rect.top > top);
    at = below < 0 ? views.length : below;
  }
  return [...views.slice(0, at), formArea, ...views.slice(at)];
}

/** The blocks a read of the page prints, each with its box: what a render's block marks outline. */
export function blockBoxes(
  model: PdfModel,
  index: number,
  arm: PdfViewSwitches,
): { readonly anchor: AnchorId; readonly kind: Block["kind"]; readonly rect: Rect }[] {
  const page = model.pages[index];
  if (page === undefined) return [];
  if (arm.view === "plain" || page.formArea === null)
    return page.blocks.map((b) => ({ anchor: b.anchor, kind: b.kind, rect: b.rect }));
  const fold = foldOf(model, index);
  const kept = page.blocks.flatMap((b) => {
    const rects = keptLines(b, fold).flatMap((i) => page.lines[i]?.rect ?? []);
    return rects.length === 0 ? [] : [{ anchor: b.anchor, kind: b.kind, rect: union(rects) }];
  });
  return [
    ...kept,
    ...(fold.rects.length === 0
      ? []
      : [{ anchor: page.formArea, kind: "form_area" as const, rect: union(fold.rects) }]),
  ];
}

export function pageView(
  model: PdfModel,
  index: number,
  arm: PdfViewSwitches,
  withBlocks: boolean,
): PageView {
  const page = model.pages[index];
  if (page === undefined) throw new Error(`no page ${index + 1}`);
  const first = page.blocks[0]?.lines[0];
  const firstLine = first === undefined ? null : (page.lines[first] ?? null);
  const scan = page.text === "scanned" || page.text === "none";
  const blocks =
    !withBlocks || scan
      ? []
      : arm.view === "fb" && page.formArea !== null
        ? folded(model, index, page.formArea)
        : page.blocks.map((b) => blockView(page, b));
  return {
    page: index + 1,
    label: page.label,
    size: page.size,
    text: page.text,
    blank: page.blank,
    tagged: model.tags !== null && page.blocks.some((b) => b.tag !== null),
    fields: page.widgets.length,
    notes: page.notes.length,
    firstLine: firstLine === null ? null : lineText(firstLine),
    blocks,
    boxes: page.darkBoxes.map((b) => ({
      anchor: b.anchor,
      words: boxWords(page, b.rect, placeOf(b.rect, pageHeight(page))),
    })),
    ...placesOn(model, page),
    ...(page.stamps.length === 0
      ? {}
      : {
          stamps: page.stamps.map((s) => ({
            at: s.at,
            text: s.text,
            size: s.size,
            running: runs(model, index, s),
          })),
        }),
  };
}

/** A stamp's words with each number left out: a running header's or footer's, alike on every page it is on. */
const unnumbered = (text: string): string => text.replace(/\d+/gu, "#");

/** Whether another page prints a stamp at the same place whose words differ from this one's at most in numbers. */
function runs(model: PdfModel, index: number, s: PageModel["stamps"][number]): boolean {
  const words = unnumbered(s.text);
  return model.pages.some(
    (q, k) => k !== index && q.stamps.some((t) => t.at === s.at && unnumbered(t.text) === words),
  );
}

/**
 * The page's places for answers, each with the answer written into the page there or else the note of ours typed in
 * it; nothing when it has none.
 */
function placesOn(model: PdfModel, page: PageModel): Pick<PageView, "places"> {
  if (page.places.length === 0) return {};
  const ours = model.notes.filter((n) => n.page === page.key && n.ours && n.kind === "free_text");
  return {
    places: page.places.map((p, k) => {
      const a = page.answers.find((x) => x.place === k);
      const n = ours.find((x) => placeNamed(x.nm) === k);
      return {
        anchor: p.anchor,
        kind: p.kind,
        label: p.label,
        boxes: Math.max(1, p.cells.length),
        written:
          a !== undefined
            ? { note: null, text: a.text }
            : n === undefined
              ? null
              : { note: n.anchor, text: n.text ?? "" },
      };
    }),
  };
}
