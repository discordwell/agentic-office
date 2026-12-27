// A header or footer of a PDF that read alike on its pages and was reworded on some of them only.
import { isSetAnew, listed, marginsOf, pagesNow, type Finding, type Margin } from "@agentic-office/service/ao/check";
import type { PageModel } from "@agentic-office/service/core/pdf/read";
import type { PdfLook } from "./parts.ts";
import { apart, COUNTED, type Place } from "./reworded-apart.ts";

/** A running line and its new words start, end or are centred within this many points of one another. */
const PLACE = 3;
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
const alike = (text: string): string => text.replace(/\d+/gu, COUNTED).replace(/\s+/gu, " ").trim();
const figures = (text: string): string[] => text.match(/\d+/gu) ?? [];
/** A text without the figures that count pages. */
function still(text: string, counts: ReadonlySet<number>): string {
  let k = -1;
  return text.replace(/\d+/gu, (d) => (counts.has(++k) ? COUNTED : d));
}

function runningOf(pages: readonly PageModel[]): Running[] {
  const all = pages.flatMap((page) => marginsOf(page).filter((m) => /\p{L}{3}/u.test(m.words)).map((m) => ({ page, m })));
  const groups: (typeof all)[] = [];
  for (const x of all) {
    // "Quay Dues" on one page and "Quay dues" on another were two lines before any change.
    const group = groups.find(([g]) => g !== undefined && g.m.words === x.m.words && alike(g.m.text) === alike(x.m.text) && level(g.m, x.m));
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

/** "page 3", "pages 1 and 3", "pages 1, 3, 5, 7, 9, 11 and 4 more". */
function pagesSaid(ns: readonly number[]): string {
  const more = ns.length - PAGES;
  return ns.length === 1 ? `page ${ns[0]}` : `pages ${listed([...ns.slice(0, PAGES).map(String), ...(more > 0 ? [`${more} more`] : [])])}`;
}

export function runningApart({ was, now }: PdfLook): Finding[] {
  if (was === null || isSetAnew(was, now)) return [];
  const { to } = pagesNow(was.model, now.model);
  return runningOf(was.model.pages).flatMap((r): Finding[] => {
    const old = still(r.line.text, r.counts);
    const places = r.pages.flatMap((p): Place<number>[] => {
      const page = to.get(p);
      if (page === undefined) return [];
      const there = marginsOf(page).filter((m) => m.words !== "" && level(m, r.line)).map((m) => still(m.text, r.counts));
      // Words painted over may stand in the page yet: the others there are what it shows.
      return there.length === 0 ? [] : [{ at: now.model.pages.indexOf(page) + 1, now: there.find((t) => t !== old) ?? old }];
    });
    const found = apart(old, places);
    if (found === null) return [];
    // Pages in a row may be a part of their own, as the winter's prices behind the summer's.
    const isPart = found.put.length > 1 && (found.put.at(-1) ?? 0) - (found.put[0] ?? 0) === found.put.length - 1;
    return [
      {
        key: `running apart ${old}`,
        at: pagesSaid(found.left),
        seen: `the ${r.line.row === "top" ? "header" : "footer"} still reads ${found.old}, where on ${pagesSaid(found.put)} it reads ${found.new} now, and it was the same on all of them`,
        fix: `Write it alike on every page${isPart ? `, unless ${pagesSaid(found.put)} are a part with a ${r.line.row === "top" ? "header" : "footer"} of its own` : ""}`,
        rank: 1,
      },
    ];
  });
}
