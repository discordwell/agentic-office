// Words past a page's edges, which no reader of the page sees and the file holds all the same: those a page of the old
// file showed and none shows now, as after a page was cut down to a part of it, and those the change set there.
import type { PageModel, PastEdge, PdfModel } from "../../core/pdf/read/index.ts";
import { pageName, type PdfRead } from "./pdf-things.ts";
import { cut, some, type Finding } from "./things.ts";

const plain = (t: string): string => t.replace(/[^\p{L}\p{N}]+/gu, "");
/** Fewer letters and figures than this past a page's edges are a page number or a mark. */
const FEW = 6;

/** What the pages of a file show, each run together so that a line broken elsewhere is found. */
const shownBy = (m: PdfModel): string[] => m.pages.map((p) => plain(p.lines.filter((l) => !l.invisible && l.covered.length === 0).map((l) => l.text).join("")));
const quoted = (lines: readonly PastEdge[]): string => some(lines.map((l) => `"${cut(l.text)}"`));
const enough = (lines: readonly PastEdge[]): boolean => plain(lines.map((l) => l.text).join("")).length >= FEW;

const sameBoxes = (a: PageModel, b: PageModel): boolean => [a.boxes.crop, a.boxes.media].every((box, k) => box.every((v, i) => Math.abs(v - ([b.boxes.crop, b.boxes.media][k]?.[i] ?? NaN)) < 1));

export function pastEdges({ model: was }: PdfRead, { model: now }: PdfRead, before: (p: PageModel) => PageModel | undefined): Finding[] {
  if (now.pages.every((p) => p.pastEdge.length === 0)) return [];
  const [showed, shows] = [shownBy(was), shownBy(now)];
  const on = (pages: readonly string[], l: PastEdge): boolean => pages.some((t) => t.includes(plain(l.text)));
  const had = was.pages.map((p) => plain(p.pastEdge.map((l) => l.text).join("")));
  return now.pages.flatMap((p): Finding[] => {
    const at = pageName(now, p);
    const old = before(p);
    const gone = p.pastEdge.filter((l) => plain(l.text) !== "" && on(showed, l) && !on(shows, l));
    // Printer's marks come with a page's larger boxes: only on a page of the same ones did the change set the words there.
    const set = old === undefined || !sameBoxes(old, p) ? [] : p.pastEdge.filter((l) => l.whole && !on(showed, l) && !on(had, l));
    const one = (key: string, lines: readonly PastEdge[], sees: string, fix: string): Finding[] =>
      enough(lines) ? [{ key: `${key} ${at}`, at, seen: `${quoted(lines)} ${lines.length === 1 ? "lies" : "lie"} past the page's edge, ${sees}`, fix, rank: 1 }] : [];
    const it = (lines: readonly PastEdge[]): string => (lines.length === 1 ? "it" : "them");
    return [
      ...one("still_past_edge", gone, `where anybody who gets the file can still read ${it(gone)}`, "Take the words themselves out of the page if nobody is to read them, as a smaller page only hides them; if they are to be read, give the page its size back"),
      ...one("set_past_edge", set, `where nobody sees ${it(set)}`, `Move ${it(set)} onto the page`),
    ];
  });
}
