// Letters under a fill that the list of a page's drawing gives as covering them, and that show all the same: the list
// tells the box a path takes and not its shape, and a frame painted round a page's words takes the box of the whole
// page. Where nothing is drawn over such a letter after the fill, what the page shows at its place is the fill alone, or
// the letter; the page is drawn once and its pixels are asked.
import type { EngineDoc } from "@agentic-office/contracts";
import type { Rect } from "@agentic-office/types";
import { decodePng, type Pixels } from "../projection/png.ts";
import { coversOn, type PageHiddenInput } from "./hidden.ts";

/** The long side of the drawing asked, in pixels. */
const LONG_SIDE = 800;
/** How far the lightest and the darkest of a letter's pixels are apart where its ink shows. */
const INK = 0x30;
/** The share of a letter's box left out along each side, where what stands beside it reaches in. */
const EDGE = 0.15;
/** The share of the letters under one fill that show from which it hides none, small marks among them. */
const OPEN = 0.5;

/** The share of a letter's box that something drawn later takes from which the box no longer tells of the letter. */
const OVER = 0.02;
/** The share from which a text drawn on it is the letter printed again. */
const AGAIN = 0.7;

/** The share of a letter's box that `by` takes. */
const share = (r: Rect, by: Rect): number =>
  (Math.max(0, Math.min(r.x1, by.x1) - Math.max(r.x0, by.x0)) * Math.max(0, Math.min(r.bottom, by.bottom) - Math.max(r.top, by.top))) /
  Math.max(1e-6, (r.x1 - r.x0) * (r.bottom - r.top));

/** Whether ink shows in a letter's box. */
function inkIn({ width, height, rgb }: Pixels, r: Rect, scale: number): boolean {
  const [dx, dy] = [EDGE * (r.x1 - r.x0), EDGE * (r.bottom - r.top)];
  const [x0, x1] = [Math.max(0, Math.floor((r.x0 + dx) * scale)), Math.min(width, Math.ceil((r.x1 - dx) * scale))];
  const [y0, y1] = [Math.max(0, Math.floor((r.top + dy) * scale)), Math.min(height, Math.ceil((r.bottom - dy) * scale))];
  let [least, most] = [255, 0];
  for (let y = y0; y < y1; y++)
    for (let x = x0; x < x1; x++) {
      const at = (y * width + x) * 3;
      const light = Math.min(rgb[at] ?? 255, rgb[at + 1] ?? 255, rgb[at + 2] ?? 255);
      [least, most] = [Math.min(least, light), Math.max(most, light)];
    }
  return most - least >= INK;
}

/** Text the page draws whose letters the engine leaves out, as it does those that stand on like ones drawn before. */
function unlisted(p: PageHiddenInput): PageHiddenInput["objects"] {
  const listed = new Set(p.chars.map((c) => c.obj));
  return p.objects.filter((o) => o.kind === "text" && !listed.has(o.index));
}

/** Those of the `covered` letters that no person sees, by index. */
export async function trulyCovered(p: PageHiddenInput, covered: ReadonlySet<number>, engine: Pick<EngineDoc, "render">): Promise<ReadonlySet<number>> {
  if (covered.size === 0) return covered;
  const [covers, twins] = [coversOn(p), unlisted(p)];
  const shows = new Set<number>();
  const asked: { readonly i: number; readonly rect: Rect; readonly by: number }[] = [];
  for (const i of covered) {
    const c = p.chars[i];
    const over = c === undefined ? [] : covers(c);
    const last = over.at(-1);
    if (c === undefined || last === undefined) continue;
    // The same letter printed again on the box, which the engine lists once.
    if (twins.some((o) => o.index > last.index && share(c.rect, o.rect) >= AGAIN)) shows.add(i);
    const after = p.objects.some((o) => o.kind !== "text" && o.index > last.index && share(c.rect, o.rect) >= OVER) || p.chars.some((d) => d.obj > last.index && share(c.rect, d.rect) >= OVER);
    if (!shows.has(i) && !after && c.ch.trim() !== "" && over.every((o) => o.kind === "path")) asked.push({ i, rect: c.rect, by: last.index });
  }
  if (asked.length > 0) {
    const drawn = decodePng(await engine.render(p.page - 1, { longSidePx: LONG_SIDE, clip: null, withForms: false, bare: true }));
    const scale = LONG_SIDE / Math.max(p.w, p.h, 1);
    for (const under of Map.groupBy(asked, (a) => a.by).values()) {
      const inked = under.filter((a) => inkIn(drawn, a.rect, scale));
      for (const { i } of inked.length >= OPEN * under.length ? under : inked) shows.add(i);
    }
  }
  return new Set([...covered].filter((i) => !shows.has(i)));
}
