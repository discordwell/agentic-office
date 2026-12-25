// Words that the work took out from under a black box, or put one over, and that the file still says openly elsewhere: a
// bookmark that names the witness whose name its page hides, or another page. A viewer shows the bookmarks beside the
// pages, so whoever gets the file reads them there.
import type { PageModel } from "../../core/pdf/read/index.ts";
import type { Lost } from "./pdf-taken-along.ts";
import { marksOf, pageName, shownOf, type PdfRead } from "./pdf-things.ts";
import { cut, some, type Finding } from "./things.ts";

const plain = (t: string): string => t.replace(/[^\p{L}\p{N}]+/gu, "").toLowerCase();
/** Whether words tell one thing from all others: a name of two words, a number of six figures or more. */
const telling = (t: string): boolean => /\p{Lu}[\p{L}'’.-]+(?:\s+\p{Lu}[\p{L}'’.-]*)+/u.test(t) || (t.match(/\d/gu) ?? []).length >= 6;
/** The most words of a run that is looked for: a longer one is a sentence, which stands once. */
const LONG = 6;

export function withheldSaid(now: PdfRead, lost: ReadonlyMap<PageModel, Lost>): Finding[] {
  const taken = new Map([...lost].flatMap(([n, l]) => l.taken.filter((t) => telling(t) && t.split(" ").length <= LONG).map((t) => [plain(t), { words: t, on: n }] as const)));
  if (taken.size === 0) return [];
  const pages = now.model.pages.map((p) => ({ at: `on ${pageName(now.model, p)}`, text: plain(p.lines.map(shownOf).join(" ")) }));
  const places = [
    ...marksOf(now).map((m) => ({ at: `in the bookmark "${cut(m.title, 48)}"`, text: plain(m.title) })),
    ...pages,
  ];
  const said = [...taken].flatMap(([key, { words, on }]) => {
    const at = places.filter((p) => p.text.includes(key)).map((p) => p.at);
    return at.length === 0 ? [] : [{ words, on, at }];
  });
  return said.map(({ words, on, at }) => ({
    key: `withheld said ${words}`,
    at: pageName(now.model, on),
    seen: `"${cut(words)}" was taken out from under the black box there, and still stands ${some(at)}, where everybody reads it`,
    fix: `Take it out there too${at.some((a) => a.startsWith("in the bookmark")) ? " (PyMuPDF: `toc = doc.get_toc(False)`, change the title, `doc.set_toc(toc)`)" : ""}, or say in your reply that it stands there`,
    rank: 1,
  }));
}
