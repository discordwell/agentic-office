// The runs of a rebuilt entry of a table of contents: its words, its number and page in the looks the old entries' runs
// have, a link to its heading with its page number a field where the old entries were (contents/links.ts).
import type { Entry } from "../contents/entries.ts";
import type { ContentsLinks } from "../contents/links.ts";
import { newRun, type W } from "../revisions/write/xml.ts";
import { escapeText } from "../xml/index.ts";

/** How an entry is written: its paragraph's properties and its runs', as markup. */
export interface EntryLook {
  readonly pPr: string;
  /** The run looks of its words, of the tab after its number, and of its page number with the tab before it. */
  readonly words: string;
  readonly tab: string;
  readonly page: string;
}

/** New runs of these texts, each in its look, one run for texts side by side in one look. */
function runsIn(w: W, texts: readonly { readonly text: string; readonly look: string }[]): string {
  const out: { text: string; look: string }[] = [];
  for (const { text, look } of texts) {
    const last = out.at(-1);
    if (last?.look === look) last.text += text;
    else if (text !== "") out.push({ text, look });
  }
  return out
    .map((r) => newRun(w, r.look === "" ? "" : `<${w.el("rPr")}>${r.look}</${w.el("rPr")}>`, r.text))
    .join("");
}

/** One mark of a field: its begin, separate or end character. */
export const mark = (w: W, type: "begin" | "separate" | "end"): string =>
  `<${w.el("r")}><${w.el("fldChar")} ${w.el("fldCharType")}="${type}"/></${w.el("r")}>`;

/** A field up to its result: its begin mark, `stale` where its result is out of date, its code and its separate mark. */
export function opened(w: W, code: string, stale = false): string {
  const begin = stale ? `<${w.el("r")}><${w.el("fldChar")}${w.attrs({ fldCharType: "begin", dirty: "true" })}/></${w.el("r")}>` : mark(w, "begin");
  const text = `<${w.el("instrText")} xml:space="preserve">${escapeText(code)}</${w.el("instrText")}>`;
  return `${begin}<${w.el("r")}>${text}</${w.el("r")}>${mark(w, "separate")}`;
}

/** An entry's runs, a link to its heading with its page a field where the old entries were (links.ts). */
export function entryRuns(
  w: W,
  e: Pick<Entry, "words" | "page" | "heading">,
  look: EntryLook,
  links: ContentsLinks,
): string {
  const [first = "", ...rest] = e.words.split("⇥");
  const paged = e.page !== "" || (links.paged && links.blank);
  const words = [
    { text: first, look: look.words },
    ...rest.flatMap((text) => [
      { text: "⇥", look: look.tab },
      { text, look: look.words },
    ]),
    { text: paged ? "⇥" : "", look: look.page },
  ];
  const page = { text: e.page, look: look.page };
  const to = links.to(e.heading);
  if (to === null) return runsIn(w, [...words, page]);
  const shown =
    links.paged && paged
      ? `${runsIn(w, words)}${opened(w, ` PAGEREF ${to} \\h `)}${runsIn(w, [page])}${mark(w, "end")}`
      : runsIn(w, [...words, page]);
  // No tracked change holds a w:hyperlink: Word links a tracked entry by a field, as here.
  return links.linked ? `${opened(w, ` HYPERLINK \\l "${to}" `)}${shown}${mark(w, "end")}` : shown;
}
