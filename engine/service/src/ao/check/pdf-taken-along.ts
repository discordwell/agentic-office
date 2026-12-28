// Words that a reader saw and that went with those under a black box beside them. A program that takes words out by a
// rectangle takes each letter that the rectangle touches, so the words before and after the box, and a line close over or
// under it, go too, and the page is blank there: nobody covered them, and nothing says that they are gone. Said of a
// page whose other letters stand where they stood.
import { dark } from "../../core/pdf/read/hidden.ts";
import type { PageModel, TextLine } from "../../core/pdf/read/index.ts";
import { lettersOf } from "../../core/pdf/read/links.ts";
import { pageName, type PdfRead } from "./pdf-things.ts";
import { cut, listed, some, type Finding } from "./things.ts";

/** Lines whose baselines are this near, in points, are the same one. */
const SAME = 1.5;
/** How far a program that writes a line again without some of its letters may set the others from where they stood. */
const SHIFT = 40;
/** The share of a page's words that stand where they stood on one that was not set anew. */
const KEPT = 0.8;
/** The fewest letters and figures of a loss: one is a stop or a mark. */
const FEW = 2;

type Box = PageModel["darkBoxes"][number]["rect"];
interface Word {
  readonly text: string;
  /** The middles of its letters, and of its line. */
  readonly xs: readonly number[];
  readonly y: number;
  readonly covered: boolean;
}
const flat = (l: TextLine): boolean => l.dir === 0 && l.aslant !== true;
const inside = (r: Box, w: Word): boolean => w.y >= r.top && w.y <= r.bottom && w.xs.some((x) => x >= r.x0 && x <= r.x1);

/** The words of a line, as its spaces part them. */
function wordsOf(l: TextLine): Word[] {
  const words: Word[] = [];
  let run: ReturnType<typeof lettersOf> = [];
  for (const c of [...lettersOf(l), { ch: " ", x: 0, covered: false }]) {
    if (c.ch.trim() !== "") run.push(c);
    else if (run.length > 0) {
      words.push({ text: run.map((o) => o.ch).join(""), xs: run.map((o) => o.x), y: (l.rect.top + l.rect.bottom) / 2, covered: run.some((o) => o.covered) });
      run = [];
    }
  }
  return words;
}

/** Whether a word of a line with this baseline stands on the page, where it stood or a little beside. */
function standsOn(p: PageModel): (base: number, w: Word) => boolean {
  const lines = p.lines.filter(flat).map((l) => ({ base: l.base, letters: lettersOf(l).filter((c) => c.ch.trim() !== "") }));
  return (base, w) =>
    lines.some(({ base: its, letters }) => {
      if (Math.abs(its - base) >= SAME) return false;
      const text = letters.map((c) => c.ch).join("");
      for (let at = text.indexOf(w.text); at >= 0; at = text.indexOf(w.text, at + 1)) if (Math.abs((letters[at]?.x ?? Infinity) - (w.xs[0] ?? 0)) < SHIFT) return true;
      return false;
    });
}

/** What a page lost against the old one, in runs of words: `taken` stood under a black box or stand under a new one, `along` were seen beside one. */
export interface Lost {
  readonly taken: readonly string[];
  readonly along: readonly string[];
}
const NOTHING: Lost = { taken: [], along: [] };

export function lostOn(old: PageModel, now: PageModel): Lost {
  const keyOf = (r: Box): string => [r.x0, r.top, r.x1, r.bottom].map(Math.round).join(" ");
  const had = new Set([...old.fills, ...old.images.map((i) => i.rect)].map(keyOf));
  const isNew = (r: Box): boolean => !had.has(keyOf(r));
  const drawn = [...old.darkBoxes.map((b) => b.rect), ...now.darkBoxes.map((b) => b.rect).filter(isNew)];
  if (drawn.length === 0) return NOTHING;
  const lines = old.lines.filter((l) => flat(l) && !l.invisible).map((l) => ({ base: l.base, high: l.rect.bottom - l.rect.top, words: wordsOf(l) }));
  // A box that withholds has words under it: a thick rule and the square before an item have none.
  const boxes = drawn.filter((b) => lines.some((l) => l.words.some((w) => inside(b, w))));
  if (boxes.length === 0) return NOTHING;
  const grounds = now.fills.filter(isNew);
  const black = [...boxes, ...grounds.filter((g) => dark(g.color))];
  // A ground or a picture that is new there covers the words on purpose too, but withholds none: a tint, a logo.
  const over = [...grounds, ...now.images.map((i) => i.rect).filter(isNew)];
  const [stands, stood] = [standsOn(now), standsOn(old)];
  const put = now.lines.filter(flat).flatMap((l) => wordsOf(l).filter((w) => !stood(l.base, w)).map(({ xs }) => ({ base: l.base, from: Math.min(...xs), to: Math.max(...xs) })));
  /** Whether other words are set where a word stood: it was changed, and did not go along. */
  const isAnew = (base: number, high: number, w: Word): boolean => put.some((n) => Math.abs(n.base - base) < high / 2 && w.xs.some((x) => x >= n.from && x <= n.to));
  let [seen, kept] = [0, 0];
  const [taken, along]: [string[][], string[][]] = [[], []];
  const anew = new Set<string[]>();
  for (const { base, high, words } of lines) {
    let last: string[][] | null = null;
    for (const w of words) {
      const boxed = w.covered || black.some((r) => inside(r, w));
      const under = boxed || over.some((r) => inside(r, w));
      const there = stands(base, w);
      if (!under) seen += 1;
      if (!under && there) kept += 1;
      const to = there ? null : boxed ? taken : !under && boxes.some((b) => w.y > b.top - high && w.y < b.bottom + high) ? along : null;
      if (to !== null && to === last) to.at(-1)?.push(w.text);
      else to?.push([w.text]);
      last = to;
      const run = along.at(-1);
      if (to === along && run !== undefined && isAnew(base, high, w)) anew.add(run);
    }
  }
  const runs = (all: readonly string[][]): string[] => all.map((r) => r.join(" ")).filter((r) => (r.match(/[\p{L}\p{N}]/gu) ?? []).length >= FEW);
  return kept < KEPT * seen ? NOTHING : { taken: runs(taken), along: runs(along.filter((r) => !anew.has(r))) };
}

export function takenAlong(now: PdfRead, lost: ReadonlyMap<PageModel, Lost>): Finding[] {
  const pages = [...lost].flatMap(([n, { taken, along }]) => (taken.length === 0 || along.length === 0 ? [] : [{ at: pageName(now.model, n), words: along }]));
  const [first] = pages;
  if (first === undefined) return [];
  const one = pages.length === 1 && first.words.length === 1;
  const quoted = pages.flatMap((p) => p.words.map((w) => `"${cut(w, 48)}"${pages.length === 1 ? "" : ` on ${p.at}`}`));
  return [
    {
      key: `taken along ${pages.map((p) => p.words.join("|")).join("|")}`,
      at: pages.length === 1 ? first.at : `pages ${listed(pages.map((p) => p.at.replace("page ", "")))}`,
      seen: `${some(quoted)} ${one ? "is" : "are"} gone with the words under the black box${one ? "" : "es"} beside ${one ? "it" : "them"}: nothing covers ${one ? "it" : "them"}, and the page is blank there now`,
      fix: "Take the words under the boxes out of the file as it was again, by rectangles that touch no word beside them (PyMuPDF takes out each letter that a rectangle touches: make each a third of a line lower at its top and higher at its foot, and no wider than the words)",
      rank: 1,
    },
  ];
}
