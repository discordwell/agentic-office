// A table of a PDF that goes on over the page without its heading row: a long one made by ReportLab whose heading row,
// filled in a colour of its own, is not said to repeat. Told of a table with lines between its columns, by whose places
// it is known again at the top of the next page; what ran on so in the file before is its owner's.
import { listed, pageName, type Finding, type PdfRead } from "@agentic-office/service/ao/check";
import { displaySize } from "@agentic-office/service/core/pdf/read";
import type { PdfLook } from "./parts.ts";
import { quoted } from "./said-once.ts";

type Page = PdfRead["model"]["pages"][number];
type Line = Page["lines"][number];

/** The places of the lines between a table's columns, from left to right, and how far they reach down the page. */
interface Grid {
  readonly at: readonly number[];
  readonly top: number;
  readonly bottom: number;
}
/** Lines from which on three columns are parted, both edges among them. */
const LINES = 4;
const [THIN, NEAR] = [2, 1.5];
/** A heading row is no higher than this, in points, and a table that a page's end cuts reaches this far down it. */
const ROW = { least: 8, most: 60 };
const FOOT = 0.7;
const HEAD = 0.25;
const highOf = (p: Page): number => displaySize(p).h;

function gridAt(page: Page, end: "top" | "bottom"): Grid | null {
  const upright = page.strokes.filter((s) => s.open !== true && s.x1 - s.x0 <= THIN && s.bottom - s.top >= ROW.least);
  const edge = end === "top" ? Math.min(...upright.map((s) => s.top)) : Math.max(...upright.map((s) => s.bottom));
  const own = upright.filter((s) => Math.abs((end === "top" ? s.top : s.bottom) - edge) <= NEAR);
  const at = own.map((s) => (s.x0 + s.x1) / 2).toSorted((a, b) => a - b).filter((x, i, all) => i === 0 || x - (all[i - 1] ?? 0) > NEAR);
  if (at.length < LINES) return null;
  // One line a column, or one a cell: those that go on from one another are the table's.
  const all = upright.filter((s) => at.some((x) => Math.abs(x - (s.x0 + s.x1) / 2) <= NEAR));
  return { at, top: Math.min(...all.map((s) => s.top)), bottom: Math.max(...all.map((s) => s.bottom)) };
}
const isSame = (a: Grid, b: Grid): boolean => a.at.length === b.at.length && a.at.every((x, i) => Math.abs(x - (b.at[i] ?? 0)) <= NEAR);

interface Head {
  readonly color: string;
  readonly words: readonly string[];
}
const middle = ({ rect: r }: Line): number => (r.top + r.bottom) / 2;

/** The table's first row, where it alone is filled in its colour, over its whole width. */
function headOf(page: Page, grid: Grid): Head | null {
  const rows = [...Map.groupBy(page.fills.filter((f) => f.x0 >= (grid.at[0] ?? 0) - 3 && f.x1 <= (grid.at.at(-1) ?? 0) + 3 && f.top >= grid.top - 3 && f.bottom <= grid.bottom + 3), (f) => `${f.color} ${Math.round(f.top)}`).values()];
  const wide = rows.filter((r) => Math.min(...r.map((f) => f.x0)) <= (grid.at[0] ?? 0) + 3 && Math.max(...r.map((f) => f.x1)) >= (grid.at.at(-1) ?? 0) - 3);
  const [first] = wide.flatMap((r) => r[0] ?? []).toSorted((a, b) => a.top - b.top);
  if (first === undefined || Math.abs(first.top - grid.top) > 3 || first.bottom - first.top < ROW.least || first.bottom - first.top > ROW.most) return null;
  if (page.fills.some((f) => f.color === first.color && f.top >= first.bottom - 1 && f.top < grid.bottom)) return null;
  const words = page.lines.filter((l) => middle(l) > first.top && middle(l) < first.bottom && l.rect.x0 >= (grid.at[0] ?? 0) - 3 && l.rect.x1 <= (grid.at.at(-1) ?? 0) + 3).map((l) => l.text.trim());
  return words.length < 2 ? null : { color: first.color, words };
}

interface Goes {
  readonly from: Page;
  readonly on: readonly Page[];
  readonly words: readonly string[];
}

function headlessIn({ model }: PdfRead): Goes[] {
  const { pages } = model;
  return pages.flatMap((from, i): Goes[] => {
    const grid = gridAt(from, "bottom");
    const head = grid === null ? null : headOf(from, grid);
    if (grid === null || head === null || grid.bottom < FOOT * highOf(from)) return [];
    const on: Page[] = [];
    for (const page of pages.slice(i + 1)) {
      const next = gridAt(page, "top");
      if (next === null || !isSame(grid, next) || next.top > HEAD * highOf(page)) break;
      const first = page.lines.filter((l) => middle(l) > next.top && middle(l) < next.top + ROW.most).map((l) => l.text).join(" ");
      if (page.fills.some((f) => f.color === head.color && f.top < next.top + ROW.most) || head.words.every((w) => first.includes(w))) break;
      on.push(page);
      if (next.bottom < FOOT * highOf(page)) break;
    }
    return on.length === 0 ? [] : [{ from, on, words: head.words }];
  });
}

export function headless({ was, now }: PdfLook): Finding[] {
  const had = new Set(was === null ? [] : headlessIn(was).map((g) => g.words.join("|")));
  return headlessIn(now).filter((g) => !had.has(g.words.join("|"))).map(({ from, on, words }): Finding => {
    const at = on.map((p) => pageName(now.model, p));
    return {
      ...{ key: `headless ${words.join("|")}`, at: at.length === 1 ? (at[0] ?? "") : `pages ${listed(at.map((p) => p.replace(/^page /u, "")))}`, rank: 3 },
      seen: `the table that begins on ${pageName(now.model, from)} goes on there without its heading row, ${quoted(words.join(" "))}`,
      fix: "Repeat that row at the top of each page (ReportLab: `repeatRows=1` in the table)",
    };
  });
}
