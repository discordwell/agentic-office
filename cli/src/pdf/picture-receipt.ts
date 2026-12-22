// What a receipt says of pictures set on pages: which page is which picture, the paper and how each stands on it,
// what was turned as the camera marked it, what is too small to read in print, that a picture's words are no text, and
// how to have a picture ao cannot read read.
import type { Drawn, PictureDrawn, PicturePage } from "@agentic-office/service/print";
import { spans } from "../limit.ts";

const and = (xs: readonly string[]): string =>
  xs.length <= 1 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;
const quoted = (name: string): string => `"${name}"`;
const pagesSaid = (ns: readonly number[]): string => `${ns.length === 1 ? "page" : "pages"} ${spans(ns).replaceAll(",", ", ")}`;

/** One page of the result that is a picture. */
export interface PictureAt {
  /** Its number in the result. */
  readonly at: number;
  readonly file: string;
  readonly page: PicturePage;
  readonly from: PictureDrawn;
}

/** A drawn file's pictures by their numbers in the result; none for a file LibreOffice drew. */
export const picturesOf = (file: string, d: Drawn, at: (page: number) => readonly number[]): PictureAt[] => {
  const from = d.facts;
  return from.kind === "picture"
    ? from.pages.flatMap((page, i) => at(i + 1).map((n) => ({ at: n, file, page, from })))
    : [];
};

/** Names past this many are given as the first to the last. */
const NAMED = 6;

/** `the pictures "a.jpg", "b.png" and "c.jpg"`, or `the 3 pages of "fax.tif"`. */
export function picturesWhat(files: readonly { readonly name: string; readonly pages: number }[]): string {
  const [first] = files;
  if (files.length === 1 && first !== undefined)
    return first.pages === 1 ? `the picture ${quoted(first.name)}` : `the ${first.pages} pages of ${quoted(first.name)}`;
  const names = files.map((f) => `${quoted(f.name)}${f.pages === 1 ? "" : ` (${f.pages} pages)`}`);
  return names.length <= NAMED
    ? `the pictures ${and(names)}`
    : `the ${names.length} pictures ${names[0] ?? ""} to ${names.at(-1) ?? ""}, one after the other`;
}

/** What page-order.md says a picture's page is of its file: `2480 × 3508 pixels`, `page 2, 1728 × 2200 pixels`. */
export const pixelsSaid = (d: PictureDrawn, page: PicturePage, n: number): string =>
  `${d.pages.length === 1 ? "" : `page ${n}, `}${page.pixels.join(" × ")} pixels`;

/** Under this many pixels to the printed inch, 10-point words are too coarse to read on paper. */
const READS = 100;

const WHY = {
  asked: "",
  beside: ", as the other pages",
  default: ", the paper a new file starts with",
} as const;

/** How the pictures stand: those that fill their paper, then those inside a margin, by the paper and why it is that. */
function standLine(all: readonly PictureAt[]): string {
  const groups = new Map<string, { readonly first: PictureAt; readonly pages: number[] }>();
  for (const p of all) {
    const key = `${p.page.fills} ${p.page.paper} ${p.page.fills ? "" : p.from.paperFrom}`;
    const group = groups.get(key) ?? { first: p, pages: [] };
    group.pages.push(p.at);
    groups.set(key, group);
  }
  const said = [...groups.values()]
    .sort((a, b) => Number(b.first.page.fills) - Number(a.first.page.fills))
    .map(({ first, pages }) => {
      const { paper, fills } = first.page;
      const one = pages.length === 1;
      if (fills) return `${pagesSaid(pages)} ${one ? "is" : "are"} filled to the edges of ${paper}, as ${one ? "a scan" : "scans"} of a page`;
      const other = paper === "A4" ? "Letter" : "A4";
      const way = first.from.paperFrom === "default" ? ` ("${first.file} · ${other}" gives ${other})` : "";
      return `${pagesSaid(pages)} ${one ? "holds its picture" : "hold their pictures"} whole inside a 1 cm margin on ${paper}${WHY[first.from.paperFrom]}${way}`;
    });
  const line = said.join("; ");
  return `${line.charAt(0).toUpperCase()}${line.slice(1)}.`;
}

/** Everything a reader must know of the pictures among a PDF's pages, a line each; none for no picture. */
export function pictureLines(all: readonly PictureAt[]): string[] {
  if (all.length === 0) return [];
  const pages = (is: (p: PictureAt) => boolean): number[] => all.filter(is).map((p) => p.at);
  const turned = pages((p) => p.page.turned);
  const small = all.filter((p) => p.page.perInch < READS);
  const cut = all.filter((p) => p.page.cut);
  const placed = pages((p) => p.from.place);
  const first = all.map((p) => p.at);
  return [
    standLine(all),
    ...(turned.length === 0 ? [] : [`Turned upright as the camera marked ${turned.length === 1 ? "it" : "them"}: ${pagesSaid(turned)}.`]),
    ...(small.length === 0
      ? []
      : [
          `Too few pixels for small words to read in print: ${small.map((p) => `page ${p.at} (${quoted(p.file)}, ${p.page.pixels.join(" × ")} pixels, ${Math.round(p.page.perInch)} to the inch)`).join("; ")}. A scan has 150 to 300; use the original or a larger copy if there is one.`,
        ]),
    ...(cut.length === 0
      ? []
      : [`Cut short: the file of ${and(cut.map((p) => `page ${p.at} (${quoted(p.file)})`))} ends before its picture does, so its lower part is missing. Ask for the file again.`]),
    `Words on ${pagesSaid(first)} are part of a picture, not text: no program can search, copy or read them out (ao does no OCR).`,
    ...(placed.length === 0 ? [] : [`Not in the PDF: where ${pagesSaid(placed)} ${placed.length === 1 ? "was photographed (GPS), which its file names" : "were photographed (GPS), which their files name"}.`]),
  ];
}

/** A file's size as a mail program shows it. */
export const sizeSaid = (bytes: number): string =>
  bytes < 100_000 ? `${Math.max(1, Math.round(bytes / 1000))} KB` : `${(bytes / 1_000_000).toFixed(1)} MB`;

const MAILED = 20_000_000;
/** Why a PDF of pictures may not go by mail, with what makes it smaller; none for one that does. */
export const heavyLine = (bytes: number): string[] =>
  bytes <= MAILED
    ? []
    : ["Most mail takes 20 to 25 MB: smaller copies of the pictures, 2000 pixels on the long side, make a smaller PDF. ao puts each in as it is."];

/** Pictures that were not read, each with why, and how to have one of a kind ao does not read. */
export function notRead(bad: readonly { readonly name: string; readonly why: string; readonly kind: boolean }[]): string {
  const other = bad.find((b) => b.kind);
  const jpeg = other?.name.replace(/\.[^.]*$/u, "");
  const how =
    other === undefined
      ? ""
      : ` ao reads JPEG, PNG and TIFF: make a JPEG of ${bad.filter((b) => b.kind).length === 1 ? "it" : "each"} and give that (on a Mac: sips -s format jpeg "${other.name}" --out "${jpeg ?? ""}.jpg").`;
  return `ao: ${bad.map((b) => `${b.name} ${b.why}`).join("; ")}. Nothing was made.${how}`;
}
