// How a sheet prints, as a save says it: the pages it takes across and down, what cuts them, and a word to write that mends it.
import { afterEach, expect, test } from "vitest";
import { made, rows, type Rows } from "../../../calls/src/testing/sheets.ts";
import { removeCopies } from "../testing/files.ts";
import { saved, savedAgain, type Edits, type Saved } from "../testing/receipt.ts";

afterEach(removeCopies);
const PRINTS = "How it prints now:";
/** A list of figures `wide` columns wide, its heading in row 1 and its last row `last`. */
const list = (wide: number, last: number): Rows => [rows(1, wide, (c) => `Column ${c}`), ...rows(2, last, (r) => rows(1, wide, (c) => r * c))];
const lines = (r: Rows, from = 1): string[] => r.map((x, k) => `${from + k} | ${x.join(" | ")}`);
/** A new sheet with these lines put into a workbook that has nothing on its own. */
const fresh = (typed: readonly string[]): Promise<Saved> => saved(made({ Plan: [] }), { "book.md": (l) => [...l, "2. New"], "sheets/New.md": () => typed });
const setUp = (r: Saved, sheet = "New"): string | undefined => r.lines("book.md").find((l) => l.includes(sheet))?.replace(/^\d+\. /u, "");
const plan = (words: string): Edits => ({ "book.md": (l) => l.map((x) => (x.startsWith("1. Plan") ? `1. Plan${words}` : x)) });
/** What the pages line of a save says: pages wide, pages tall and the scale. */
const pages = (r: Saved): string[] => r.under(PRINTS).flatMap((l) => /prints about (\d+) pages? wide and (\d+) tall at about (\d+)%/u.exec(l)?.slice(1, 4).join(" ") ?? []);

test("a new sheet prints one page wide, turned where it is wider than a page, its heading on each page and not over another list", async () => {
  expect(setUp(await fresh(lines(list(8, 100))))).toMatch(/^New · prints row 1 atop each page · (?:\w+ · )?one page wide/u);
  expect(setUp(await fresh(lines(list(14, 30))))).toMatch(/^New · (?:\w+ · )?one page wide · landscape/u);
  const two = await fresh([...lines([["Tool", "Days"], ...rows(2, 30, (r) => [`T${r}`, r])]), ...lines([["Boat", "Hours"], ...rows(1, 90, (r) => [`B${r}`, r])], 33)]);
  expect(setUp(two)).toMatch(/^New · prints row 33 atop each page/u);
});

test("a new sheet is of the paper of the country its words and amounts tell of, or of none where they tell nothing", async () => {
  const paper = async (...words: string[]): Promise<string | undefined> => /· (A4|Letter)/u.exec(setUp(await fresh(words.map((w, k) => `A${k + 1}: ${w}`))) ?? "")?.[1];
  expect([await paper("Fee", "£3"), await paper("Gebühr für die Straße und den Hafen", "Rechnung an die Werft"), await paper("Color of the harbor", "3"), await paper("Fee", "$3"), await paper("Fee", "3")]).toEqual(["A4", "A4", "Letter", undefined, undefined]);
});

test("a sheet made wider than its page is said with its columns on each and prints on one with the words offered", async () => {
  const r = await saved(made({ Plan: list(8, 100) }), { "format.md": (l) => [...l, "widths: A 40"] });
  expect([pages(r), /columns A:E \| F:H/u.test(r.under(PRINTS)[0] ?? ""), r.under(PRINTS)[1]?.includes("` · one page wide` on its line in book.md prints it one page across at about 82%")]).toEqual([["2 3 100"], true, true]);
  expect(pages(await savedAgain(r.path, plan(" · one page wide")))).toEqual(["1 2 82"]);
});

test("a long text that sets the printed width is said with the rows its lines take, and typed so it prints one page wide", async () => {
  const long = "the rope was cut and tied again at the second thwart so look at it ".repeat(4).trim();
  const r = await saved(made({ Plan: list(4, 9) }), { "sheets/Plan.md": (l) => [...l, `A14: ${long}`] });
  const [, most = "", to = ""] = /lines of at most (\d+) characters, one a cell in A14 to A(\d+)/u.exec(r.receipt) ?? [];
  expect([pages(r)[0]?.slice(0, 1), most]).toEqual(["3", "42"]);
  const cut = long.match(new RegExp(`.{1,${most}}(?: |$)`, "gu")) ?? [];
  expect(cut.length).toBe(Number(to) - 13);
  expect(pages(await savedAgain(r.path, { "sheets/Plan.md": (l) => [...l.filter((x) => !x.startsWith("A14:")), ...cut.map((x, k) => `A${14 + k}: ${x.trim()}`)] }))).toEqual(["1 1 100"]);
});

test("a sheet too small to read is said with what sets its width, a chart or its columns, and reads with the words offered", async () => {
  const many = await fresh(lines(list(40, 30)));
  expect([pages(many), many.receipt.includes("its 40 columns set its width; with ` · prints column A at the left of each page` in place of ` · one page wide`")]).toEqual([["1 1 29"], true]);
  expect(pages(await savedAgain(many.path, { "book.md": (l) => l.map((x) => (x.includes("New") ? x.replace(" · one page wide", " · prints column A at the left of each page") : x)) }))).toEqual(["4 1 100"]);
  const chart = 'chart: column "C" · at J2:Z20 · categories A2:A9 · series B2:B9 named B1';
  const drawn = await saved(made({ Plan: list(8, 20) }), { ...plan(" · one page wide"), "charts.md": (l) => [...l.filter((x) => x !== "(no charts)"), "## Plan", chart] });
  const [, place = ""] = /with `at ([A-Z]+\d+:[A-Z]+\d+)` on chart 1's line/u.exec(drawn.receipt) ?? [];
  expect(Number(pages(drawn)[0]?.split(" ")[2])).toBeLessThan(50);
  const moved = await savedAgain(drawn.path, { "charts.md": (l) => l.map((x) => x.replace("at J2:Z20", `at ${place}`)) });
  expect([moved.exit, moved.receipt.includes("too small to read"), drawn.receipt.includes("too small to read")]).toEqual([0, false, true]);
});

test("pages that show nothing, a chart that a page's end cuts, and a heading on the first page alone are said with their mends", async () => {
  const ruled = await saved(made({ Plan: list(4, 9) }), { "format.md": (l) => [...l, "A10:D300: border"] });
  expect([pages(ruled), ruled.receipt.includes("pages 2 to 7 down show no value"), ruled.receipt.includes("` · prints only A1:D45`")]).toEqual([["1 7 100"], true, true]);
  expect(pages(await savedAgain(ruled.path, plan(" · prints only A1:D45")))).toEqual(["1 1 100"]);
  const chart = await saved(made({ Plan: list(4, 60) }), { "charts.md": (l) => [...l.filter((x) => x !== "(no charts)"), "## Plan", 'chart: column "C" · at A40:D55 · categories A2:A9 · series B2:B9 named B1'] });
  expect(chart.under(PRINTS)).toEqual([expect.stringMatching(/chart 1 .* cut across pages 1 and 2 down, as page 1 ends at row 48/u)]);
  const head = await saved(made({ Plan: list(4, 120) }), plan(" · frozen at A2 · one page wide"));
  expect(head.under(PRINTS)[1]).toContain("first of its 3 pages alone; if the person wants it on each, ` · prints row 1 atop each page`");
});
