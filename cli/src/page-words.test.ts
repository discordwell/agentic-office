// Which lines of drawn pages are a header's or footer's, by the words the file gives those and the place they have.
import { describe, expect, it } from "vitest";
import type { PageText } from "./page-lines.ts";
import { bodyOf } from "./page-words.ts";

/** A page of lines, each with its foot in points from the page's upper edge. */
const page = (n: number, high: number, ...lines: readonly (readonly [string, number])[]): PageText => ({
  ...{ page: n, high, lines: lines.map(([l]) => l), feet: lines.map(([, at]) => at / high) },
});
/** The body's lines of each page. */
const bodies = (pages: readonly PageText[], margins: readonly string[]): string[][] => {
  const body = bodyOf(pages, margins);
  return pages.map((p, i) => p.lines.filter((_, k) => body[i]?.[k] === true));
};

describe("the lines of a page's body", () => {
  it("leave out a page number under a header that holds a number too", () => {
    const pages = [1, 2, 3].map((n) => page(n, 842, ["Orchard rules 2027", 40], [`Rule ${n} is kept.`, 90], [String(n), 805]));
    expect(bodies(pages, ["Orchard rules 2027", "1"])).toEqual([["Rule 1 is kept."], ["Rule 2 is kept."], ["Rule 3 is kept."]]);
  });

  it("leave out a footer that takes two lines", () => {
    const pages = [1, 2].map((n) => page(n, 842, [`Rule ${n} is kept.`, 90], ["Rules of the orchard and of its gates", 793], [`Page ${n}`, 804]));
    expect(bodies(pages, ["Rules of the orchard and of its gates Page 1"])).toEqual([["Rule 1 is kept."], ["Rule 2 is kept."]]);
  });

  it("leave out a header and a footer on a page that is turned", () => {
    const pages = [842, 595, 842].map((high, k) => page(k + 1, high, ["Orchard rules", 43], [`Rule ${k + 1} is kept.`, 90], [`Page ${k + 1}`, high - 37]));
    expect(bodies(pages, ["Orchard rules", "Page 1"])).toEqual([["Rule 1 is kept."], ["Rule 2 is kept."], ["Rule 3 is kept."]]);
  });

  it("hold a title that the header repeats, on the first page and on each", () => {
    const first = [page(1, 842, ["Orchard rules", 40], ["Orchard rules", 90], ["Keep the gate shut.", 120]), page(2, 842, ["Orchard rules", 40], ["Prune in winter.", 90])];
    expect(bodies(first, ["Orchard rules"])).toEqual([["Orchard rules", "Keep the gate shut."], ["Prune in winter."]]);
    const each = [1, 2, 3].map((n) => page(n, 842, ["Orchard rules", 40], ["Orchard rules", 90], [`Copy ${n}.`, 120]));
    expect(bodies(each, ["Orchard rules"])).toEqual([1, 2, 3].map((n) => ["Orchard rules", `Copy ${n}.`]));
  });
});
