// Words past a page's edges, which no reader of the page sees and the file holds all the same: those a page of the old
// file showed and none shows now, as after a page was cut down to a part of it, and those the change set there.
import type { PageModel, PastEdge, PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import { clippedOn } from "./pdf-clipped.ts";
import { pageName, shownOf, type PdfRead } from "./pdf-things.ts";
import { cut, listed, some, type Finding } from "./things.ts";

const plain = (t: string): string => t.replace(/[^\p{L}\p{N}]+/gu, "");
/** Fewer letters and figures than this past a page's edges are a page number or a mark. */
const FEW = 6;
/** Pages whose words are quoted. */
const PAGES = 4;

/** A line that ends this near the page's edge, in points, while words lie past the edge, is cut there. */
const EDGE = 14;
/** Whether a line of a page runs on past its edge, and not only words that lie past it whole, as under its foot. */
export const runsPast = (p: PageModel): boolean => p.pastEdge.length === 0 || p.pastEdge.some((l) => !l.whole);
/** The side of a page that a line of it reaches. */
export function edgeReached({ boxes: { crop }, rotate }: PageModel): (l: TextLine) => "right" | "left" | null {
  const wide = rotate % 180 === 0 ? crop[2] - crop[0] : crop[3] - crop[1];
  return (l) => (l.dir !== 0 ? null : l.rect.x1 > wide - EDGE ? "right" : l.rect.x0 < EDGE ? "left" : null);
}

/** What the pages of a file show, each run together so that a line broken elsewhere is found. */
const shownBy = (m: PdfModel): string[] => m.pages.map((p) => plain(p.lines.map(shownOf).join("")));
const quoted = (lines: readonly PastEdge[]): string => some(lines.map((l) => `"${cut(l.text)}"`));
const lie = (lines: readonly PastEdge[]): string => `${quoted(lines)} ${lines.length === 1 ? "lies" : "lie"} past the page's edge`;
const enough = (lines: readonly PastEdge[]): boolean => plain(lines.map((l) => l.text).join("")).length >= FEW;

interface Left {
  readonly at: string;
  readonly lines: readonly PastEdge[];
}

const sameBoxes = (a: PageModel, b: PageModel): boolean => [a.boxes.crop, a.boxes.media].every((box, k) => box.every((v, i) => Math.abs(v - ([b.boxes.crop, b.boxes.media][k]?.[i] ?? NaN)) < 1));

export function pastEdges({ model: was }: PdfRead, { doc, model: now }: PdfRead, before: (p: PageModel) => PageModel | undefined): Finding[] {
  if (now.pages.every((p) => p.pastEdge.length === 0)) return [];
  const [showed, shows] = [shownBy(was), shownBy(now)];
  const on = (pages: readonly string[], l: PastEdge): boolean => pages.some((t) => t.includes(plain(l.text)));
  const had = was.pages.map((p) => plain(p.pastEdge.map((l) => l.text).join("")));
  // Words set beside others that lay there already, as a mark drawn across the page, come with them as one line.
  const stood = [...new Set(was.pages.flatMap((p) => p.pastEdge.map((l) => l.text)))].filter((t) => plain(t).length >= FEW).sort((a, b) => b.length - a.length);
  const ownWords = (l: PastEdge): PastEdge => ({ ...l, text: stood.reduce((t, o) => t.replace(o, " "), l.text).trim() });
  const left: Left[] = [];
  const put = now.pages.flatMap((p): Finding[] => {
    const at = pageName(now, p);
    const old = before(p);
    const gone = p.pastEdge.filter((l) => plain(l.text) !== "" && on(showed, l) && !on(shows, l));
    // Printer's marks come with a page's larger boxes: only on a page of the same ones did the change set the words there.
    const set = old === undefined || !sameBoxes(old, p) ? [] : p.pastEdge.filter((l) => l.whole && !on(showed, l) && !on(had, l)).map(ownWords).filter((l) => plain(l.text) !== "");
    const it = (lines: readonly PastEdge[]): string => (lines.length === 1 ? "it" : "them");
    if (enough(gone)) left.push({ at, lines: gone });
    if (!enough(set)) return [];
    // What a clip cuts away was not to show: a figure taken out of another page brings the rest of it along.
    const away = plain(clippedOn(doc, p).map((a) => a.ch).join(""));
    const lost = set.filter((l) => !away.includes(plain(l.text)));
    if (!enough(lost)) return [];
    return [{ key: `set_past_edge ${at}`, at, seen: `${lie(lost)}, where nobody sees ${it(lost)}`, fix: `Move ${it(lost)} onto the page`, rank: 1 }];
  });
  return [...stillThere(left), ...put];
}

/** The words of the old file that no page shows any more, in one finding: a list of names may stand past the edges of the last page alone. */
function stillThere(left: readonly Left[]): Finding[] {
  const [first] = left;
  if (first === undefined) return [];
  const at = left.length === 1 ? first.at : `pages ${listed(left.map((l) => l.at.replace("page ", "")))}`;
  const more = left.length - PAGES;
  const on = left.slice(0, PAGES).map((l) => `on ${l.at} ${quoted(l.lines)}`);
  const seen = left.length === 1 ? lie(first.lines) : `words lie past the edges, ${on.join("; ")}${more > 0 ? `; and those on ${more} more` : ""}`;
  return [{
    key: `still_past_edge ${at}`, at, rank: 1,
    seen: `${seen}, where anybody who gets the file can still read them; pdftotext and pymupdf pass over what the page clips, pypdf's \`extract_text\` gives it`,
    fix: "Take the words themselves out if nobody is to read them (pymupdf: `add_redact_annot` over what is not to show and `apply_redactions` on the old page, before it is cut or placed), as a smaller page only hides them; if they are to be read, give the page its size back",
  }];
}
