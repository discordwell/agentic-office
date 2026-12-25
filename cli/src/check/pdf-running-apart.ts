// A header or footer of a PDF that read alike on its pages and was reworded on some of them only, so one page says
// "Issue 3" and the next "Issue 2". Named only where every page with other words has the same new ones: a file whose
// chapters got headers of their own is not a slip.
import { cut, listed, marginsOf, pagesNow, type Finding, type Margin } from "@agentic-office/service/ao/check";
import type { PageModel } from "@agentic-office/service/core/pdf/read";
import type { PdfLook } from "./parts.ts";

/** A running line and its new words start, end or are centred within this many points of one another. */
const PLACE = 3;
/** Words before those that differ that a quote keeps. */
const BEFORE = 3;
/** So few words after them are quoted too. */
const AFTER = 2;
/** Page numbers a line names; past these, by how many. */
const PAGES = 6;

const middle = (m: Margin): number => (m.x0 + m.x1) / 2;
/** Whether two lines in the margins of two pages stand at one place. */
const level = (a: Margin, b: Margin): boolean =>
  a.row === b.row && Math.abs(a.off - b.off) <= 1.5 && [a.x0 - b.x0, a.x1 - b.x1, middle(a) - middle(b)].some((d) => Math.abs(d) <= PLACE);

/** A line that read the same on some of the old pages, but for figures that differ from page to page. */
interface Running {
  readonly line: Margin;
  /** The figures of it, by their place in it, that differ from page to page. */
  readonly counts: ReadonlySet<number>;
  readonly pages: readonly PageModel[];
}
const figures = (text: string): string[] => text.match(/\d+/gu) ?? [];
/** A text without the figures that count pages. */
function still(text: string, counts: ReadonlySet<number>): string {
  let k = -1;
  return text.replace(/\d+/gu, (d) => (counts.has(++k) ? "#" : d));
}

function runningOf(pages: readonly PageModel[]): Running[] {
  const all = pages.flatMap((page) => marginsOf(page).filter((m) => /\p{L}{3}/u.test(m.words)).map((m) => ({ page, m })));
  const groups: (typeof all)[] = [];
  for (const x of all) {
    const group = groups.find(([g]) => g !== undefined && g.m.words === x.m.words && level(g.m, x.m));
    if (group === undefined) groups.push([x]);
    else group.push(x);
  }
  return groups.flatMap((g): Running[] => {
    const [first] = g;
    if (first === undefined || g.length < 2) return [];
    const own = g.map((x) => figures(x.m.text));
    const counts = new Set((own[0] ?? []).flatMap((d, k) => (own.every((f) => f[k] === d) ? [] : [k])));
    return [{ line: first.m, counts, pages: g.map((x) => x.page) }];
  });
}

/** Whether a line has all the letters of `old` in their order yet: words put after it fill it in, as a name after "Initials" does, and a stamp over it is no wording. */
function holdsAll(now: string, old: string): boolean {
  let k = 0;
  const letters = [...old.replace(/\s/gu, "")];
  for (const ch of now) if (ch === letters[k]) k++;
  return k === letters.length;
}

/** "page 3", "pages 1 and 3", "pages 1, 3, 5, 7, 9, 11 and 4 more". */
function pagesSaid(ns: readonly number[]): string {
  const more = ns.length - PAGES;
  return ns.length === 1 ? `page ${ns[0]}` : `pages ${listed([...ns.slice(0, PAGES).map(String), ...(more > 0 ? [`${more} more`] : [])])}`;
}

/** Two wordings of one line, their page numbers as "#", each as the words that differ and a few before them. */
function quoted(a: string, b: string): [string, string] {
  const [x, y] = [a.split(" "), b.split(" ")];
  const least = Math.min(x.length, y.length);
  let head = 0;
  while (head < least && x[head] === y[head]) head++;
  let tail = 0;
  while (tail < least - head && x.at(-1 - tail) === y.at(-1 - tail)) tail++;
  const counted = x.slice(0, head).findLastIndex((w) => w.includes("#")) + 1;
  const near = Math.max(counted, head - BEFORE);
  const from = near < 2 ? counted : near;
  const after = tail <= AFTER && !x.slice(x.length - tail).some((w) => w.includes("#")) ? 0 : tail;
  const part = (w: readonly string[]): string => `"${from > 0 ? "…" : ""}${cut(w.slice(from, w.length - after).join(" "), 60)}${after > 0 ? "…" : ""}"`;
  // Words only taken out show in the whole line.
  return head + tail === least ? [`"${cut(a, 90)}"`, `"${cut(b, 90)}"`] : [part(x), part(y)];
}

export function runningApart({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const { to } = pagesNow(was.model, now.model);
  return runningOf(was.model.pages).flatMap((r): Finding[] => {
    const old = still(r.line.text, r.counts);
    const pages = r.pages.flatMap((p) => {
      const page = to.get(p);
      if (page === undefined) return [];
      const at = now.model.pages.indexOf(page) + 1;
      const there = marginsOf(page).filter((m) => m.words !== "" && level(m, r.line)).map((m) => m.text);
      // Words painted over may stand in the page yet: the others there are what it shows.
      const others = there.filter((t) => still(t, r.counts) !== old);
      return there.length === 0 ? [] : [{ at, text: others[0] ?? null }];
    });
    const [left, put] = [pages.filter((p) => p.text === null), pages.flatMap((p) => (p.text === null ? [] : [{ at: p.at, text: p.text }]))];
    const [first] = put;
    if (left.length === 0 || first === undefined) return [];
    const said = still(first.text, r.counts);
    if (holdsAll(said, old) || put.some((p) => still(p.text, r.counts) !== said)) return [];
    const [before, after] = quoted(old, said);
    const name = r.line.row === "top" ? "header" : "footer";
    return [
      {
        key: `running apart ${old}`,
        at: pagesSaid(left.map((p) => p.at)),
        seen: `the ${name} still reads ${before}, where on ${pagesSaid(put.map((p) => p.at))} it reads ${after} now, and it was the same on all of them`,
        fix: "Write it alike on every page",
        rank: 1,
      },
    ];
  });
}
