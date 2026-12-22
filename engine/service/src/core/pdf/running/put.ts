// The running lines a page is given, or prints with other numbers, as they are drawn: in the file's own look and its own
// font where that holds their letters, as marked as a header or a footer, and none over what the page has there.
import type { EngineDoc } from "@agentic-office/contracts";
import type { Rect, StampAt } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import type { Fonts } from "../print/choose.ts";
import { boxOfRow, placedAt, Taken, type PlacedRow } from "../print/place.ts";
import { regionOf } from "../print/script.ts";
import type { DrawnLine } from "../print/write.ts";
import { decodePng } from "../projection/png.ts";
import { catalogOf, displaySize, type PageModel, type PageStamp, type PdfModel } from "../read/index.ts";
import { textAt } from "../read/values.ts";
import { contentStreams } from "../read/pages.ts";
import { paginationOpens } from "../stamp/page.ts";
import type { Page } from "../words/page.ts";
import type { Splice } from "../words/write.ts";
import { charsOfRun, lookOfRun, offOf, type RunLine, type RunPart } from "./lines.ts";
import type { RunText } from "./plan.ts";

/** Why a page's running line is not as the plan has it. */
export type RunRefusal = "letters" | "taken" | "unread";

/** A stamp of the page taken out of its content: the bytes that go, and the page's characters that go with them. */
export function takenOut(doc: ObjectDoc, p: Page, s: PageStamp): { readonly splice: Splice; readonly chars: readonly number[] } | null {
  const held = s.in;
  if (held === null) return null;
  const stream = contentStreams(doc, p.node).indexOf(held.stream);
  const show = [...p.marks.keys()].find((x) => "stream" in x.in && x.in.stream === stream && x.at >= held.from && x.end <= held.to);
  if (show === undefined) return null;
  return {
    splice: { in: show.in, at: held.from, end: held.to, text: "" },
    chars: charsOfRun(p, s),
  };
}

/** How far a part of a line of page `p` is from its side by where its letters start and end, not their ink. */
function offAt(p: Page, line: RunLine, part: RunPart): number {
  const { w } = displaySize(p.page);
  const on = charsOfRun(p, line.of).filter((i) => {
    const r = p.chars[i]?.rect;
    return r !== undefined && r.x0 >= part.x0 - 1 && r.x1 <= part.x1 + 1;
  });
  const ends = on.flatMap((i) => p.glyphs[i]?.[0] ?? []).map((g) => ({ x0: g.from.x, x1: g.to.x }));
  return ends.length === 0 ? part.off : offOf(part.col, { x0: Math.min(...ends.map((e) => e.x0)), x1: Math.max(...ends.map((e) => e.x1)) }, w);
}

/** The line set on the page as `like` prints it, each part from its side of the paper; or no font at hand has its letters. */
export function setRun(doc: ObjectDoc, page: PageModel, like: Page | null, t: RunText, fonts: Fonts): DrawnLine[] | "letters" {
  const look = like === null ? null : lookOfRun(doc, like, t.line.of);
  if (like === null || look === null) return "letters";
  const { w, h } = displaySize(page);
  const lang = textAt(doc, catalogOf(doc), "Lang");
  const out: DrawnLine[] = [];
  for (const [k, part] of t.line.parts.entries()) {
    const text = t.texts[k] ?? part.text;
    const set = fonts.set(text, "", look, null, regionOf(text, text, lang));
    if ("missing" in set) return "letters";
    const off = offAt(like, t.line, part);
    const x = part.col === "left" ? off : part.col === "right" ? w - off : w / 2 + off;
    const base = (t.line.row === "top" ? t.line.base : h - t.line.base) + part.under;
    const rows = placedAt([set.runs], look.size, look.size, { side: part.col, x, base, room: w });
    const box = boxOfRow(rows[0] as PlacedRow, look.size);
    const at = `${t.line.row} ${part.col}` satisfies StampAt;
    out.push({ rows, size: look.size, colour: look.colour, mark: paginationOpens(page, at, box) });
  }
  return out;
}

/** How far a ground's colours may be apart to be one, and how far it and the words' colour are to be, of 255. */
const [EVEN, APART] = [24, 90];
const light = (r: number, g: number, b: number): number => 0.3 * r + 0.59 * g + 0.11 * b;

/** Whether the page is drawn in one colour in a box, one the words can be read on. */
async function evenGround(engine: EngineDoc, index: number, page: PageModel, box: Rect, colour: string): Promise<boolean> {
  const { w, h } = displaySize(page);
  const { width, height, rgb } = decodePng(await engine.render(index, { longSidePx: Math.round(Math.max(w, h)), clip: null, withForms: true }));
  const [sx, sy] = [width / w, height / h];
  const all: number[] = [];
  for (let y = Math.max(0, Math.floor(box.top * sy)); y < Math.min(height, box.bottom * sy); y++)
    for (let x = Math.max(0, Math.floor(box.x0 * sx)); x < Math.min(width, box.x1 * sx); x++) {
      const k = 3 * (y * width + x);
      all.push(light(rgb[k] ?? 255, rgb[k + 1] ?? 255, rgb[k + 2] ?? 255));
    }
  const [low, high] = [Math.min(...all), Math.max(...all)];
  const [r, g, b] = [1, 3, 5].map((k) => Number.parseInt(colour.slice(k, k + 2), 16));
  const ink = light(r ?? 0, g ?? 0, b ?? 0);
  return high - low <= EVEN && Math.min(Math.abs(low - ink), Math.abs(high - ink)) >= APART;
}

/** Whether a line may stand where it is set: on paper with nothing else there, or on one colour of a picture or panel. */
export async function fitsOn(engine: EngineDoc, model: PdfModel, p: Page, index: number, line: DrawnLine): Promise<boolean> {
  const [row] = line.rows;
  if (row === undefined) return true;
  const { w, h } = displaySize(p.page);
  const box = boxOfRow(row, line.size);
  if (box.x0 < 0 || box.top < 0 || box.x1 > w || box.bottom > h) return false;
  const on = new Taken(p, model).under(box, line.size);
  if (on !== null && on !== "edge") return false;
  const grounds = p.objects.some((o) => o.kind !== "text" && o.kind !== "form" && o.rect.x0 < box.x1 && o.rect.x1 > box.x0 && o.rect.top < box.bottom && o.rect.bottom > box.top);
  return !grounds || evenGround(engine, index, p.page, box, line.colour);
}
