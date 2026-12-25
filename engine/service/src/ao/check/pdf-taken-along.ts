// Words that a reader saw and that went with those under a black box beside them. A program that takes words out by a
// rectangle takes each letter that the rectangle touches, so the words before and after the box, and a line close over or
// under it, go too, and the page is blank there: nobody covered them, and nothing says that they are gone. Said of a
// page whose other letters stand where they stood.
import type { PageModel, TextLine } from "../../core/pdf/read/index.ts";
import { lettersOf, pageName, type PdfRead } from "./pdf-things.ts";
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

/** What a page lost against the old one, in runs of words: `taken` stood under a box or stand under a new one, `along` were seen beside one. */
export interface Lost {
  readonly taken: readonly string[];
  readonly along: readonly string[];
}
const NOTHING: Lost = { taken: [], along: [] };

export function lostOn(old: PageModel, now: PageModel): Lost {
  const boxes = [...old.darkBoxes, ...now.darkBoxes].map((b) => b.rect);
  if (boxes.length === 0) return NOTHING;
  const stands = standsOn(now);
  const keyOf = (r: Box): string => [r.x0, r.top, r.x1, r.bottom].map(Math.round).join(" ");
  const had = new Set([...old.fills, ...old.images.map((i) => i.rect)].map(keyOf));
  // A ground or a picture that is new there, and the new black boxes, cover the words on purpose.
  const over = [...now.fills, ...now.images.map((i) => i.rect), ...now.darkBoxes.map((b) => b.rect)].filter((r) => !had.has(keyOf(r)));
  let [seen, kept] = [0, 0];
  const [taken, along]: [string[][], string[][]] = [[], []];
  for (const l of old.lines.filter((x) => flat(x) && !x.invisible)) {
    const high = l.rect.bottom - l.rect.top;
    let last: string[][] | null = null;
    for (const w of wordsOf(l)) {
      const under = w.covered || over.some((r) => inside(r, w));
      const there = stands(l.base, w);
      if (!under) seen += 1;
      if (!under && there) kept += 1;
      const to = there ? null : under ? taken : boxes.some((b) => w.y > b.top - high && w.y < b.bottom + high) ? along : null;
      if (to !== null && to === last) to.at(-1)?.push(w.text);
      else to?.push([w.text]);
      last = to;
    }
  }
  const runs = (all: readonly string[][]): string[] => all.map((r) => r.join(" ")).filter((r) => (r.match(/[\p{L}\p{N}]/gu) ?? []).length >= FEW);
  return kept < KEPT * seen ? NOTHING : { taken: runs(taken), along: runs(along) };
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
