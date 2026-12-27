// The answers of a PDF's form that their boxes do not show whole, whoever filled it: by the look the file stores, which
// most viewers draw, letters of the answer that are not in it or that stand past the box's edge; and by Preview, which
// lays an answer out itself from its value (core/pdf/fill/layout.ts), the lines its box has no room for.
import type { FieldModel, WidgetModel } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { point, times, walkContent } from "../../core/pdf/content/walk.ts";
import { frame } from "../../core/pdf/fill/appearance.ts";
import { drawFont, textWidth } from "../../core/pdf/fill/fonts.ts";
import { pdfkitShows, pdfkitSize } from "../../core/pdf/fill/layout.ts";
import type { ObjectDoc } from "../../core/pdf/objects/index.ts";
import { toDisplay, type PageModel } from "../../core/pdf/read/index.ts";
import { showsElse } from "./pdf-answers.ts";
import { lookOf } from "./pdf-looks.ts";
import type { PdfRead } from "./pdf-things.ts";

export interface CutAnswer {
  readonly field: FieldModel;
  readonly answer: string;
  /** What is seen of it. */
  readonly shows: string;
  /** "part": its look leaves letters out; "piled": it draws them one on another; "start": the first of them stand left of a box that has room for them all; "end": they stand past the box's right side; "lines": over or under it; "Preview": that program alone cuts it. */
  readonly how: "part" | "piled" | "start" | "end" | "lines" | "Preview";
  /** The largest whole size under its own at which its box shows all of it in Preview too; null for none that reads. */
  readonly fits: number | null;
}

/** The share of a capital's height that must show for a letter to be read. */
const SEEN = 0.6;
const CAPITAL = 0.7;
/** The least size an answer reads at. */
export const LEAST_READ = 6;
/** Fewer letters than this lost at an edge may be the measure's own slip. */
const LOST = 2;

/** Letters that start nearer than this share of their size to the one before stand on it. */
const PILED = 0.1;

const letters = (t: string): string => t.normalize("NFKC").replace(/[^\p{L}\p{N}]+/gu, "").toLowerCase();

/** The letters a field's look draws, those of them that stand in its box, and how many are beside it, how far it begins left of a box it would fit, 0 for not, and how many are on the one before; null where they cannot be told. */
function drawnIn(doc: ObjectDoc, w: WidgetModel, page: PageModel): { readonly all: string; readonly seen: string; readonly beside: number; readonly left: number; readonly piled: number } | null {
  const look = lookOf(doc, w.ref);
  if (look === null || look.onto === null || page.rotate !== 0) return null;
  const { onto } = look;
  let [all, seen, beside, piled, told] = ["", "", 0, 0, true];
  let [from, to] = [Infinity, -Infinity];
  let last: { readonly x: number; readonly y: number } | null = null;
  walkContent(doc, [look.data], look.resources, {
    show: ({ start, state, glyphs }) => {
      const m = times(start, onto);
      if (state.mode === 3) return;
      if (state.font === null || Math.abs(m[1]) > 0.01 || Math.abs(m[2]) > 0.01) told = false;
      for (const g of glyphs) {
        const ch = state.font?.char(g.code) ?? null;
        if (ch === null) told = false;
        const [a, b] = [point(m, g.x, 0), point(m, g.x + g.w, CAPITAL * state.size)];
        const r = toDisplay(page, [Math.min(a.x, b.x), Math.min(a.y, b.y), Math.max(a.x, b.x), Math.max(a.y, b.y)]);
        const across = (r.x0 + r.x1) / 2 > w.rect.x0 && (r.x0 + r.x1) / 2 < w.rect.x1;
        const high = Math.min(r.bottom, w.rect.bottom) - Math.max(r.top, w.rect.top) >= SEEN * (r.bottom - r.top);
        all += ch ?? "";
        seen += across && high ? (ch ?? "") : " ";
        beside += across ? 0 : letters(ch ?? "").length;
        if (letters(ch ?? "") === "") continue;
        [from, to] = [Math.min(from, r.x0), Math.max(to, r.x1)];
        piled += last !== null && Math.hypot(a.x - last.x, a.y - last.y) < PILED * state.size ? 1 : 0;
        last = a;
      }
      [all, seen] = [`${all} `, `${seen} `];
    },
    mark: () => {},
    paint: () => {},
    enters: () => true,
  });
  const left = to - from <= w.rect.x1 - w.rect.x0 ? Math.max(0, w.rect.x0 - from) : 0;
  return told ? { all, seen: seen.replace(/\s+/gu, " ").trim(), beside, left, piled } : null;
}

/** What Preview shows of an answer of several lines it lays out in its box, and the largest size under its own that shows all of it. */
function inPreview(doc: ObjectDoc, f: FieldModel, w: WidgetModel, answer: string): { readonly shown: string; readonly cut: string; readonly fits: number | null } | null {
  const font = drawFont(doc, w.look.fontName);
  if (font === null || !f.flags.multiline) return null;
  const { box } = frame(w);
  const size = pdfkitSize(w.look.size);
  const at = (s: number): { readonly shown: string; readonly cut: string } => pdfkitShows(font, box, answer, s, true);
  let fits: number | null = size > LEAST_READ ? size - 1 : null;
  while (fits !== null && letters(at(fits).cut) !== "") fits = fits > LEAST_READ ? fits - 1 : null;
  return { ...at(size), fits };
}

function cutIn(doc: ObjectDoc, f: FieldModel, w: WidgetModel, page: PageModel, answer: string): CutAnswer | null {
  const value = letters(answer);
  const [drawn, preview] = [drawnIn(doc, w, page), inPreview(doc, f, w, answer)];
  const fits = preview?.fits ?? null;
  const [all, seen] = [letters(drawn?.all ?? ""), letters(drawn?.seen ?? "")];
  if (drawn !== null && all !== "") {
    if (all.length < value.length && value.includes(all) && Number(all) !== Number(value)) return { field: f, answer, shows: f.flags.comb ? drawn.all.replace(/\s+/gu, "") : drawn.all.trim(), how: "part", fits };
    if (drawn.piled >= LOST && 2 * drawn.piled >= all.length) return { field: f, answer, shows: "", how: "piled", fits };
    const lost = all.length - seen.length;
    if (drawn.left > 0 && lost > 0) return { field: f, answer, shows: drawn.seen, how: "start", fits };
    if (lost >= LOST) return { field: f, answer, shows: drawn.seen, how: 2 * drawn.beside >= lost ? "end" : "lines", fits };
  }
  return preview !== null && preview.shown.trim() !== "" && letters(preview.cut).length >= LOST ? { field: f, answer, shows: preview.shown, how: "Preview", fits } : null;
}

/** The text fields of a form whose answer a box does not show whole, each once, at the first box that does not. */
export function cutAnswers({ doc, model }: PdfRead): CutAnswer[] {
  const pages = new Map(model.pages.map((p) => [p.key, p] as const));
  return (model.form?.fields ?? []).flatMap((f): CutAnswer[] => {
    const answer = f.value.v === "text" ? f.value.text.trim() : "";
    if (f.kind !== "text" || answer === "" || f.flags.password || f.flags.richText || f.flags.fileSelect) return [];
    for (const w of f.widgets) {
      const page = pages.get(w.page);
      const cut = w.visible === "yes" && page !== undefined ? cutIn(doc, f, w, page, answer) : null;
      if (cut !== null) return [cut];
    }
    return [];
  });
}

/** An answer of one line that has no look yet, and the room its letters take at the size its field asks for. */
export interface Undrawn {
  readonly field: FieldModel;
  readonly answer: string;
  readonly page: PageModel;
  readonly box: Rect;
  readonly size: number;
  readonly wide: number;
}
export function undrawnAnswers({ doc, model }: PdfRead): Undrawn[] {
  const pages = new Map(model.pages.map((p) => [p.key, p] as const));
  return (model.form?.fields ?? []).flatMap((f) => {
    const answer = f.value.v === "text" ? f.value.text.trim() : "";
    if (f.kind !== "text" || answer === "" || f.flags.multiline || f.flags.comb || f.flags.password || showsElse(doc, f) !== "") return [];
    return f.widgets.flatMap((w): Undrawn[] => {
      const [page, font, size] = [pages.get(w.page), drawFont(doc, w.look.fontName), w.look.size];
      const letters = font?.encode(answer);
      if (w.visible !== "yes" || page === undefined || font === null || size <= 0 || letters === undefined || letters.missing.length > 0) return [];
      return [{ field: f, answer, page, box: w.rect, size, wide: textWidth(font, letters.codes, size) }];
    });
  });
}

export interface OverCells {
  readonly field: FieldModel;
  readonly answer: string;
  readonly cells: number;
  /** The characters past the last cell. */
  readonly past: string;
  /** The answer without the dashes, spaces and slashes in it, where the cells hold that; null for one that is too long without them too. */
  readonly bare: string | null;
}

/** The answers that have more characters than their field takes (/MaxLen), `cells`: of the fields that draw one for each, whose programs leave the rest out, or of the others. */
export function overCells({ model }: PdfRead, cells = true): OverCells[] {
  return (model.form?.fields ?? []).flatMap((f): OverCells[] => {
    const answer = f.value.v === "text" ? f.value.text.trim() : "";
    const [all, most] = [[...answer.normalize("NFC")], f.maxLen ?? 0];
    const drawsCells = f.flags.comb && !f.flags.multiline;
    if (f.kind !== "text" || drawsCells !== cells || f.flags.password || f.flags.fileSelect || most < 1 || all.length <= most) return [];
    if (!f.widgets.some((w) => w.visible === "yes")) return [];
    const bare = answer.replace(/(?<=[\p{L}\p{N}])[-\u2010-\u2013/\s]+(?=[\p{L}\p{N}])/gu, "");
    return [{ field: f, answer, cells: most, past: all.slice(most).join(""), bare: bare !== answer && [...bare.normalize("NFC")].length <= most ? bare : null }];
  });
}
