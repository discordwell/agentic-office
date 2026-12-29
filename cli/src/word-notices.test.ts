// What a Word file's save and look say beside the lines written: words typed by hand where Word has a form for them, a
// property left behind, and what a drawn page shows of a table.
import { expect, it } from "vitest";
import { cell, file, grid, laidOut, p, saved, under, written } from "@agentic-office/calls/testing/word-folder";
import { HEADING } from "@agentic-office/calls/testing/word";
import { handHeadings, staleProperties } from "@agentic-office/service/ao";
import { linesDown } from "./lines-down.ts";
import { loneHeads } from "./lone-head.ts";
import { bodyLinesIn, pageSpans } from "./page-lines.ts";
import { withReadAsBefore } from "./read-as-before.ts";
import { splitTables } from "./split-table.ts";
import { typedRules } from "./typed-rules.ts";
import { writtenTableNotes } from "./written-tables.ts";

const ROW = "_".repeat(40);
const text = file(p("Rota", HEADING), p("The rota moves to Mondays."), p("Who", HEADING), p("The office answers."));

it("rows of underscores typed as lines to sign on are named once, with the tab stop that draws one; a file's own, and a short blank, are not", () => {
  const body = (...lines: string[]): Map<string, string> => new Map([["body.md", lines.join("\n")]]);
  expect(typedRules(body("Pledge"), body("Pledge", "Signed by", ROW, `Date: ${ROW}`))).toEqual([expect.stringMatching(/^body\.md lines 3 to 4 are lines typed with underscores.*`\[tabs \d+ pt underlined/u)]);
  expect(typedRules(body(ROW), body(ROW, "Witness", ROW))).toEqual([]);
  expect(typedRules(body("Pledge"), body("Pledge", "Paid by ____ on the day."))).toEqual([]);
});

it("a save that found nothing to write names each edited line that reads again as before, with both readings", async () => {
  const s = await saved(file(p("One.", '<w:spacing w:after="240"/>'), p("End.")), written(["12 pt after", "0 pt before · 12 pt after"]));
  const now = new Map([...s.folder.before].map(([path, t]) => [path, t.replace("12 pt after", "0 pt before · 12 pt after")]));
  const said = withReadAsBefore(s.told, s.folder.before, now, await laidOut(s.file));
  expect(s.told).toContain("no change was needed");
  expect(said).not.toContain("no change was needed");
  expect(said).toMatch(/- body\.md line 1: you wrote "\[0 pt before · 12…", and it reads "\[12…"\./u);
  expect(withReadAsBefore(s.told, s.folder.before, s.folder.before, s.folder.after)).toBe(s.told);
});

it("a short bold line with room of its own over text is named with the heading style the file has; bold words in a sentence and bold lines alike are not", async () => {
  const cases: readonly (readonly [readonly string[], number])[] = [
    [["[centered · 10 pt after] **Questions**", "Call the office."], 1],
    [["**Note:** the rota starts on Monday.", "Call the office."], 0],
    [["[6 pt after] **Monday**", "[6 pt after] **Tuesday**"], 0],
  ];
  for (const [typed, said] of cases) {
    const s = await saved(text, under("office answers", ...typed));
    const lines = handHeadings(s.folder.before, s.folder.after);
    expect([typed[0], lines.length]).toEqual([typed[0], said]);
    if (said > 0) expect(lines[0]).toMatch(/body\.md line 5\..*use Heading 1, written as a # line/u);
  }
});

it("a property that still holds words the save replaced is named with them, and not where the save writes it too", async () => {
  const from = (await saved(file(p("Tally of 12 May 2032"), p("Forty nests.")), { "styles.md": written(['title ""', 'title "Tally, 12 May 2032"']) })).file;
  const stale = async (styles: (all: string[]) => string[]): Promise<string[]> => {
    const s = await saved(from, { "body.md": written(["12 May", "9 June"]), "styles.md": styles });
    if (s.report.outcome === "refused") throw new Error(s.told);
    return staleProperties(s.folder.before, s.folder.after, s.report);
  };
  expect(await stale((all) => all)).toEqual([expect.stringMatching(/^The file's title still reads "Tally, 12 May 2032", with "12 May", which this save replaced in body\.md line 1/u)]);
  expect(await stale(written(["12 May", "9 June"]))).toEqual([]);
});

const kegs = (table: string, over = "{ppppp2} The skeins of each keg:"): string => ["{ppppp1} # Kegs", over, `{ttttt1} ${table}`, "{rrrrr1} | [shaded E2EFD9] **Keg** | [shaded E2EFD9] **Skeins** |", "{rrrrr2} | Woad | 12 |", "{rrrrr3} | Weld | 9 |", "{ppppp3} Swill in the beck."].join("\n");
const LINED = "⟦table · 3 rows × 2 columns · Table Grid⟧";

it("a look names a table whose first row stands alone at a page's foot, with the line over it that is not kept yet, and none whose first row repeats", () => {
  const cases: readonly (readonly [string, number, RegExp])[] = [
    [kegs(LINED), 1, /starts at its foot with its first row alone, \{rrrrr1\}.*\[keep with next\] on \{ppppp2\}/u],
    [kegs(LINED, "{ppppp2} [keep with next] The skeins of each keg:"), 1, /^(?!.*\{ppppp2\})/u],
    [kegs("[header row] ⟦table · 3 rows × 2 columns · header row · Table Grid⟧"), 0, /./u],
  ];
  for (const [body, n, says] of cases) {
    const lines = bodyLinesIn([body]);
    const spans = pageSpans([["Kegs", "The skeins of each keg:", "Keg", "Skeins"], ["Woad 12", "Weld 9", "Swill in the beck."]], lines);
    const notes = loneHeads([1, 2], spans, lines);
    expect(notes).toHaveLength(n);
    for (const note of notes) expect(note.said).toMatch(says);
  }
});

it("a look names a short table that splits near a full page's foot, and none kept whole or starting higher up", () => {
  const rows = ["Weaver Dyer", "Signed Signed", "Printed Printed", "Role Role", "Date Date"];
  const said = (terms: number, look = ""): string[] => {
    const over = Array.from({ length: terms }, (_, i) => `Term ${i + 1} of the loan.`);
    const lines = bodyLinesIn([[...over.map((t, i) => `{p${String(i).padStart(5, "0")}} ${t}`), `{ttttt1} ${look}⟦table · 5 rows × 2 columns · Table Grid⟧`, ...rows.map((r, i) => `{rrrrr${i}} | ${r.replace(" ", " | ")} |`), "{ppppp9} End."].join("\n")]);
    const drawn = (page: number, on: readonly string[]) => ({ page, lines: on, feet: on.map((_, k) => 0.1 + k * 0.028) });
    const pages = [drawn(1, [...over, ...rows.slice(0, 3)]), drawn(2, [...rows.slice(3), "End."])];
    return splitTables(pages, pageSpans(pages.map((x) => x.lines), lines), lines, new Set()).map((n) => n.said);
  };
  expect(said(28)).toEqual([expect.stringMatching(/starts near its foot and splits, its last 2 rows on page 2: \[kept on one page\]/u)]);
  expect([said(8), said(28, "[kept on one page] ")]).toEqual([[], []]);
});

it("words side by side on a drawn page are one line", () => {
  const page = { page: 1, lines: ["Billhook", "splits rods", "Froe", "cleaves laths"], tops: [0.1, 0.1, 0.13, 0.13], feet: [0.12, 0.12, 0.15, 0.15] };
  expect(linesDown(page, [true, true, true, true])).toBe(2);
  expect(linesDown(page, [true, true, false, false])).toBe(1);
});

it("a look names a column of figures the session wrote that do not line up, and a total's that are not bold", async () => {
  const rows = [["Kite part", "Purse"], ["Spools", "Type."], ["Spars", "Type."], ["Total", "Type."]];
  const bold = "<w:b/>";
  const seed = file(p("Costs."), grid("", ...rows.map(([a = "", b = ""]) => cell(a, a === "Total" ? { look: bold } : {}) + cell(b))), p("End."));
  const notes = async (look: string, total = ""): Promise<string[]> => {
    const s = await saved(seed, written([/\| Spools \| Type\./u, `| Spools | ${look}1,450`], [/\| Spars \| Type\./u, `| Spars | ${look}85`], [/(\*\*Total\*\*) \| Type\./u, `$1 | ${look}${total}1,535${total}`]));
    return writtenTableNotes(seed, s.file, bodyLinesIn([s.folder.after.get("body.md") ?? ""]));
  };
  expect((await notes("")).join(" ")).toMatch(/right-aligned.*bold/su);
  expect(await notes("[right-aligned] ", "**")).toEqual([]);
});
