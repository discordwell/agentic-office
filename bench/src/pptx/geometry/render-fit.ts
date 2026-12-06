// A rendered PDF's words paired with the deck's pieces: each text piece's words are found in its slide's page, in
// pdftotext's reading order, by its text; a word whose box passes the right or bottom edge of the piece's box less its
// insets, by more than 0.02 in, is overflow as Impress draws it. Bullets and list numbers that the PDF draws as words
// and the piece's text does not hold are skipped. Pure: it reads words already extracted, never runs a process.
import type { DeckRead, SlideRead } from "../reader/index.ts";
import { effectiveBody } from "../inherit/index.ts";
import { slideGeometry, type PieceGeometry } from "./extent.ts";

/** One page per slide, in points from the top left, as pdftotext -bbox-layout writes them. */
export interface RenderedWords {
  readonly pages: readonly {
    readonly width: number;
    readonly height: number;
    readonly words: readonly (readonly [
      text: string,
      xMin: number,
      yMin: number,
      xMax: number,
      yMax: number,
    ])[];
  }[];
}

export interface RenderFit {
  readonly slide: number;
  readonly path: readonly number[];
  readonly words: number;
  readonly paired: number;
  /** How far the farthest word passes the box less its insets, EMU; 0 when none does. */
  readonly right: number;
  readonly bottom: number;
  readonly status: "fits" | "overflows" | "not_paired";
}

const TOLERANCE = 18_288;
const fold = (w: string): string => w.normalize("NFKC").trim();
/** A word the PDF draws for a bullet or a list number: no letter, or a short number or letter with a stop. */
const ignorable = (w: string): boolean =>
  !/[\p{L}\p{N}]/u.test(w) || /^(\d{1,3}|[a-zA-Z]|[ivxlc]{1,6})[.)]$/i.test(w);

function textPieces(list: readonly PieceGeometry[]): PieceGeometry[] {
  return list.flatMap((g) =>
    g.piece.kind === "group"
      ? textPieces(g.members)
      : g.piece.text !== null && g.box !== null
        ? [g]
        : [],
  );
}

const wordsOf = (g: PieceGeometry): string[] =>
  (g.piece.text?.paragraphs ?? [])
    .flatMap((p) =>
      p.runs
        .map((r) => (r.kind === "break" ? " " : "text" in r ? r.text : ""))
        .join("")
        .split(/\s+/),
    )
    .map(fold)
    .filter((w) => w !== "" && !ignorable(w));

/** The run of unused page words that matches the most of `want` from its start, skipping ignorable words. */
function bestRun(
  page: readonly string[],
  used: ReadonlySet<number>,
  want: readonly string[],
): number[] {
  let best: number[] = [];
  for (let s = 0; s < page.length; s++) {
    if (used.has(s) || page[s] !== want[0]) continue;
    const hit: number[] = [];
    let k = 0;
    for (let i = s; i < page.length && k < want.length; i++) {
      if (used.has(i)) break;
      if (page[i] === want[k]) {
        hit.push(i);
        k++;
      } else if (!ignorable(page[i] ?? "")) break;
    }
    if (hit.length > best.length) best = hit;
  }
  return best;
}

function fitsOn(
  deck: DeckRead,
  slide: SlideRead,
  index: number,
  page: RenderedWords["pages"][number],
): RenderFit[] {
  const sx = deck.size.cx / Math.max(1, page.width);
  const sy = deck.size.cy / Math.max(1, page.height);
  const words = page.words.map((w) => fold(w[0]));
  const used = new Set<number>();
  const pieces = textPieces(slideGeometry(deck, slide))
    .map((g) => ({ g, want: wordsOf(g) }))
    .filter((p) => p.want.length > 0)
    .sort((a, b) => b.want.length - a.want.length);
  return pieces.map(({ g, want }) => {
    const hit = bestRun(words, used, want);
    for (const i of hit) used.add(i);
    const body = effectiveBody(deck, slide, { piece: g.path });
    const box = g.box ?? { x: 0, y: 0, w: 0, h: 0 };
    const right = box.x + box.w - (body?.rIns ?? 91_440);
    const bottom = box.y + box.h - (body?.bIns ?? 45_720);
    const over = hit.map((i) => page.words[i]).filter((w) => w !== undefined);
    const r = Math.max(0, ...over.map((w) => w[3] * sx - right));
    const b = Math.max(0, ...over.map((w) => w[4] * sy - bottom));
    const paired = hit.length;
    const status =
      paired === 0 ? "not_paired" : r > TOLERANCE || b > TOLERANCE ? "overflows" : "fits";
    return { slide: index, path: g.path, words: want.length, paired, right: r, bottom: b, status };
  });
}

/** Every text piece of every slide, paired with its page's words. Pages follow slides in p:sldIdLst order. */
export function renderFit(deck: DeckRead, rendered: RenderedWords): RenderFit[] {
  return deck.slides.flatMap((slide, i) => {
    const page = rendered.pages[i];
    return page === undefined ? [] : fitsOn(deck, slide, i, page);
  });
}
