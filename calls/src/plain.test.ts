// Words that somebody typed go in through `plain` as those words, whatever ao would read in them, in every kind of
// line. The signs are the notation's own set, so one that is added later is tried here too. A document has no letter
// ⇥ or ↵: they are its tab and its line break, however they are written.
import { ESCAPABLE } from "@agentic-office/contracts/marks";
import { expect, test } from "vitest";
import { plain, words as wordsOf } from "./index.ts";
import { changed, linesOf, named } from "./testing/calls.ts";
import { field, HEADING, ITEM, link, para, partOf, run, table, word } from "./testing/word.ts";

const clubs = word(
  para(run("Loft rules"), { props: HEADING }) +
    para(run("The loft is swept weekly.")) +
    para(run("Dues are paid monthly."), { props: ITEM }) +
    table([
      ["Berth", "Boat"],
      ["North", "Skiff"],
    ]) +
    para(run("The end.")),
);

/** Each sign of the notation where it could mean something: alone, first, round words, between them. */
const signs = [...ESCAPABLE].filter((s) => s !== "⇥" && s !== "↵").flatMap((s) => [s, `${s} rent`, `${s}${s}rent${s}${s}`, `5 ${s} 3 ${s} 2`]);
/** What starts a line as a list's number or bullet, a clause's number, a caption's, a comment's or a look's. */
const starts = [
  "12. March is a Friday", "3) skiffs", "(a) skiffs", "b. skiffs", "iv. skiffs", "(iv) skiffs", "A. Teal signs", "2.", "4", "2.1 Scope",
  "2.2. Scope", "2A. Skiffs", "2A skiffs", "C1 skiffs", "A.1 skiffs", "Clause 2 says so", "Appendix B Hygiene", "On 4 May", "Table 1: Fees",
  "• skiffs", "· skiffs", "– none –", "— none", "↳ skiffs", "- none -", "[x] done", "[centered] done", "[^1]", "| a | b |",
  "{abc123} skiffs", "[skiffs]{colour red}", "[skiffs](https://tern.example)", "<u>skiffs</u>", "**skiffs**", "C:\\new\\table", "\\2. skiffs", "5\u00a0kg", "\"skiffs\"", "the skiff's oars",
  "⟦x⟧", "see ⟦pic 1⟧ and ⟦⟦a⟧ b⟧", " skiffs", "  3) skiffs", " (a) skiffs", " • skiffs", "  | a |", " ⟦x⟧",
];

test.each([
  ["a paragraph", "swept", (t: string) => t],
  ["a heading", "Loft rules", (t: string) => `# ${t}`],
  ["an item", "Dues", (t: string) => `- ${t}`],
  ["a cell", "North", (t: string) => `| ${t} | Gig |`],
])("words written by plain are those words in %s, on its line and on a new one", async (_, holds, written) => {
  const line = await named(clubs, holds);
  const kind = (text: string): string => /^(?:#+ |- |\| )?(?:⟨[^⟩]*⟩ )?/u.exec(text)?.[0].replace(/\d+/u, "n") ?? "";
  const lines = await linesOf(clubs);
  const at = lines.findIndex((l) => l.line === line);
  for (const words of [...signs, ...starts])
    for (const fresh of [false, true]) {
      const text = written(plain(words));
      const { file } = await changed(clubs, [fresh ? { after: line, text } : { line, text }], { tracked: false });
      const held = [...partOf(file).matchAll(/<w:p[ >].*?<\/w:p>/gsu)].map(([p]) => [...p.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join(""));
      expect(held).toContain(words.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;"));
      const now = await linesOf(file);
      expect(now).toHaveLength(lines.length + (fresh ? 1 : 0));
      expect(kind(now[at + (fresh ? 1 : 0)]?.text ?? "")).toBe(kind(lines[at]?.text ?? ""));
    }
});

test.each([
  ["a paragraph", (t: string) => t, (t: string) => t],
  ["a paragraph with its look", (t: string) => `[centered · 6 pt after] ${t}`, (t: string) => t],
  ["a heading", (t: string) => `## ⟨2.1⟩ ${t}`, (t: string) => t],
  ["an item", (t: string) => `  - ⟨(a)⟩ ${t}`, (t: string) => t],
  ["a cell", (t: string) => `| Berth | [centered] ${t} ¶ ${t} | 4 |`, (t: string) => `Berth\t${t}\n${t}\t4`],
  ["a page head", (t: string) => `[section 1 · first-page header · Arial 9 pt] [Header] ${t}`, (t: string) => t],
  ["a footnote", (t: string) => `[^1]: ${t}`, (t: string) => t],
])("words gives back what was given to plain in %s", (_, written, read) => {
  for (const typed of [...signs, ...starts, "Berth\t4"]) expect(wordsOf(written(plain(typed)))).toBe(read(typed));
});

test("words gives a line of read as a person sees it", async () => {
  const [head, linked, , boats, page, sum] = await linesOf(
    word(
      para(run("Loft rules"), { props: HEADING }) +
        para(run("See ") + link("rIdList", run("the 2*3 list")) + run(", ") + "<w:r><w:rPr><w:b/></w:rPr><w:t>today</w:t></w:r>" + run(".")) +
        table([["North", "Skiff"]]) +
        para(run("Page ") + field("PAGE", "3")) +
        para('<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>a=b</m:t></m:r></m:oMath>'),
      { links: { rIdList: "https://tern.example/list" } },
    ),
  );
  expect([head, linked, boats, page, sum].map((l) => wordsOf(l?.text ?? ""))).toEqual([
    "Loft rules",
    "See the 2*3 list, today.",
    "North\tSkiff",
    "Page 3",
    "a=b",
  ]);
});
