// The pages of a PDF whose words are in no text of it: a picture of a page, as a scanner makes, a picture with a few
// words set over it, and a page of drawings. The Word file has nothing made up for them; the receipt names each, where
// it stood among the words, and what to do.
import type { PageModel, PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import { coveredBy } from "../../core/pdf/read/text-kind.ts";
import { displaySize } from "../../core/pdf/read/pages.ts";
import type { Unit } from "./read.ts";
import type { NotCarried } from "./types.ts";

/** A page with no words that pictures cover this share of is a picture of a page, its margins left white. */
const MOST = 0.5;
/** Words fewer than this many letters on a page a picture covers are set over it: a scan's own are in the picture. */
const FEW = 200;
/** How many of the words beside a page the receipt gives. */
const WORDS = 7;

type Lines = ReadonlySet<TextLine>;
/** How many letters a page's own words have, its `running` heads and feet left out. */
const letters = (p: PageModel, running: Lines): number =>
  p.lines.reduce((n, l) => (running.has(l) ? n : n + l.text.replace(/\s/gu, "").length), 0);

type Kind = "scan" | "written" | "drawn" | "text";

function kindOf(p: PageModel, running: Lines): Kind {
  const { w, h } = displaySize(p);
  const few = letters(p, running);
  if (p.text === "scanned" || (few === 0 && coveredBy(p.images.map((i) => i.rect), w, h, MOST))) return "scan";
  if (p.text === "mixed" && few < FEW) return "written";
  return few === 0 && !p.blank && p.text === "none" && p.images.length === 0 && p.stamps.length === 0 ? "drawn" : "text";
}

const pagesOf = (kinds: readonly Kind[], kind: Kind): number[] => kinds.flatMap((k, i) => (k === kind ? [i + 1] : []));

/** The pages by what they are: scans, scans with words set over them, and pages of drawings alone. */
export function picturePages(model: PdfModel, running: Lines): Pick<NotCarried, "scans" | "written" | "drawn"> {
  const kinds = model.pages.map((p) => kindOf(p, running));
  return { scans: pagesOf(kinds, "scan"), written: pagesOf(kinds, "written"), drawn: pagesOf(kinds, "drawn") };
}

const said = (line: TextLine): string[] => line.text.trim().replace(/[.,;:]$/u, "").split(/\s+/u);

/** Each run of scans and the words it stood between: those before it, or those after where it comes first. */
export function placesOf(scans: readonly number[], units: readonly Unit[]): NotCarried["stood"] {
  const runs: number[][] = [];
  for (const p of scans) {
    const run = runs.at(-1);
    if (run !== undefined && !units.some((u) => u.page > (run.at(-1) ?? 0) && u.page < p)) run.push(p);
    else runs.push([p]);
  }
  return runs.flatMap((pages): NotCarried["stood"] => {
    const before = units.findLast((u) => u.page < (pages[0] ?? 0))?.lines.at(-1);
    const after = units.find((u) => u.page > (pages.at(-1) ?? 0))?.lines[0];
    if (before !== undefined) return [{ pages, side: "after", words: said(before).slice(-WORDS).join(" ") }];
    return after === undefined ? [] : [{ pages, side: "before", words: said(after).slice(0, WORDS).join(" ") }];
  });
}
