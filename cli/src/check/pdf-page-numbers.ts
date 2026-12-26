// The numbers of a PDF's pages that no longer hold together since pages went in, out or elsewhere: those printed at
// their feet that run 2, 5, 3 now, and those a viewer shows beside them (/PageLabels), which a script leaves on the
// places they had, so that it calls "2" the page that prints 1.
import { listed, marginsOf, pageName, pagesNow, type Finding } from "@agentic-office/service/ao/check";
import type { PageModel } from "@agentic-office/service/core/pdf/read";
import type { PdfLook } from "./parts.ts";

/** Pages from which on a file is one whose pages print their numbers, and the share of its pages that do. */
const FEW = 3;
const MOST = 0.5;
/** Pages one line names. */
const NAMED = 6;

const TOKENS = /(?<![\p{L}\p{N}.,/-])(?:\d{1,4}|[ivxlc]{1,7})(?![\p{L}\p{N}]|[.,/-]\p{N})/giu;
/** What stands first or last in a line of a page's margins, where its number does: "ii", "Harvest book 12", "4 of 9". */
function printedOn(p: PageModel): ReadonlySet<string> {
  return new Set(
    marginsOf(p).flatMap(({ text }) => {
      const line = text.trim();
      return [...line.matchAll(TOKENS)].filter((m) => m.index === 0 || m.index + m[0].length === line.length || /^(?:page|p\.|seite|página|pagina|side|sida)?\s*[-–|]?\s*$/iu.test(line.slice(0, m.index))).map((m) => m[0]);
    }),
  );
}

/** How far each page's printed number is from its place in the file, the same for most: a book's own pages after its front matter. */
function countOf(pages: readonly PageModel[], printed: (p: PageModel) => ReadonlySet<string>): Map<PageModel, number> {
  const by = Map.groupBy(
    pages.flatMap((p, k) => [...printed(p)].filter((t) => /^\d+$/u.test(t)).map((t) => ({ p, n: Number(t), off: k - Number(t) }))),
    (x) => x.off,
  );
  const most = [...by.values()].reduce<{ p: PageModel; n: number }[]>((a, b) => (b.length > a.length ? b : a), []);
  return most.length >= FEW && most.length >= MOST * pages.length ? new Map(most.map((x) => [x.p, x.n])) : new Map();
}

export function pageNumbers({ was, now }: PdfLook): Finding[] {
  if (was === null) return [];
  const { to } = pagesNow(was.model, now.model);
  const from = new Map([...to].map(([o, n]) => [n, o] as const));
  // Of a file whose pages mostly went, as one cut out of it, the numbers tell where they stood.
  if (to.size < MOST * was.model.pages.length) return [];
  const cache = new Map<PageModel, ReadonlySet<string>>();
  const printed = (p: PageModel): ReadonlySet<string> => {
    const found = cache.get(p) ?? printedOn(p);
    cache.set(p, found);
    return found;
  };
  return [...outOfOrder(), ...labelsApart()];

  function outOfOrder(): Finding[] {
    const old = countOf(was?.model.pages ?? [], printed);
    const run = now.model.pages.flatMap((p) => {
      const o = from.get(p);
      const n = o === undefined ? undefined : old.get(o);
      return n === undefined || !printed(p).has(String(n)) ? [] : [n];
    });
    const back = run.findIndex((n, k) => k > 0 && n < (run[k - 1] ?? 0));
    if (back < 0) return [];
    const shown = run.slice(Math.max(0, back - 2), back + 3);
    return [
      {
        key: `page numbers order ${run.join(" ")}`,
        at: "the pages",
        seen: `the numbers printed on them run ${listed(shown.map(String))} now, as pages stand elsewhere than they did`,
        fix: "Print the numbers anew in the pages' order, or say in your reply that they are those of the file as it was",
        rank: 2,
      },
    ];
  }

  function labelsApart(): Finding[] {
    const pages = was?.model.pages ?? [];
    // Labels that only count the pages from one say what a viewer says without them.
    if (pages.every((p, k) => p.label === null || p.label === String(k + 1))) return [];
    const apart = now.model.pages.flatMap((p, k) => {
      const [label, o] = [p.label ?? String(k + 1), from.get(p)];
      return o?.label == null || o.label === label || !printed(o).has(o.label) || !printed(p).has(o.label) || (printed(p).has(label) && !printed(o).has(label)) ? [] : [{ p, prints: o.label, label }];
    });
    const [first] = apart;
    if (first === undefined) return [];
    const more = apart.length - 1;
    const gone = now.model.pages.every((p) => p.label === null);
    return [
      {
        key: `page numbers labels ${apart.map((a) => a.label).slice(0, NAMED).join(" ")}`,
        at: pageName(now.model, first.p),
        seen: `a viewer calls it page "${first.label}" now, where "${first.prints}" is printed on it${more === 0 ? "" : `, and ${more} more so`}: ${gone ? "the file's own page labels are gone" : "the file's page labels stayed on the places they had"}`,
        fix: "Set the labels again as the pages print them (PyMuPDF: `doc.set_page_labels([{\"startpage\": 0, \"style\": \"r\", \"firstpagenum\": 1}, …])`, one entry for each run of numbers)",
        rank: 2,
      },
    ];
  }
}
