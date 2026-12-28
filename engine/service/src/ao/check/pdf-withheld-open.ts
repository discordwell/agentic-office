// A note that the work wrote beside a black box, "Withheld: a private address", where the words under the box are in
// the page still: the box is only drawn over them, so whoever gets the file selects and copies them. The note tells its
// reader that they were kept back, and they were not.
import type { PageModel } from "../../core/pdf/read/index.ts";
import { lettersOf } from "../../core/pdf/read/links.ts";
import { pageName, type PdfRead } from "./pdf-things.ts";
import { cut, listed, type Finding } from "./things.ts";

const WITHHELD = /^\W{0,2}(?:withheld|redacted|exempt from (?:release|disclosure))\b/iu;
/** The fewest letters and figures under a box that make a word one can read. */
const FEW = 3;

/** How many of a page's black boxes have words under them that its content still holds. */
function openOn(p: PageModel): number {
  const covered = p.lines.filter((l) => l.dir === 0).flatMap((l) => lettersOf(l).filter((c) => c.covered && /[\p{L}\p{N}]/u.test(c.ch)).map((c) => ({ x: c.x, y: (l.rect.top + l.rect.bottom) / 2 })));
  return p.darkBoxes.filter(({ rect: r }) => covered.filter((c) => c.x >= r.x0 && c.x <= r.x1 && c.y >= r.top && c.y <= r.bottom).length >= FEW).length;
}

export function withheldOpen(now: PdfRead, before: (p: PageModel) => PageModel | undefined, was: PdfRead): Finding[] {
  const had = new Set(was.model.notes.map((n) => (n.text ?? "").trim()));
  const pages = now.model.pages.flatMap((p) => {
    const notes = now.model.notes.filter((n) => n.page === p.key && n.hidden !== true).map((n) => (n.text ?? "").trim()).filter((t) => !had.has(t));
    const printed = new Set(before(p)?.lines.map((l) => l.text.trim()));
    const said = [...notes, ...p.lines.map((l) => l.text.trim()).filter((t) => !printed.has(t))].find((t) => WITHHELD.test(t));
    const boxes = said === undefined ? 0 : openOn(p);
    return said === undefined || boxes === 0 ? [] : [{ at: pageName(now.model, p), said, boxes }];
  });
  const [first] = pages;
  if (first === undefined) return [];
  const one = pages.length === 1 && first.boxes === 1;
  return [
    {
      key: `withheld open ${pages.map((p) => p.at).join(" ")}`,
      at: pages.length === 1 ? first.at : `pages ${listed(pages.map((p) => p.at.replace("page ", "")))}`,
      seen: `"${cut(first.said, 48)}" ${pages.length === 1 ? "stands" : "and the like stand"} beside ${one ? "a black box" : "black boxes"}, and the words under ${one ? "it are" : "them are"} in the file still: ${one ? "it is" : "they are"} only drawn over the words, which anybody can select and copy`,
      fix: "Take the words themselves out (PyMuPDF: `page.add_redact_annot(rect, fill=(0, 0, 0))` for each box, then `page.apply_redactions()`), or say in your reply that this file is not safe to give out as it is",
      rank: 1,
    },
  ];
}
