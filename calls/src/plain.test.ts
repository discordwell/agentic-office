// Words that somebody typed go in through `plain` as those words, whatever ao would read in them, in every kind of
// line. The signs are the notation's own set, so one that is added later is tried here too. A document has no letter
// ⇥ or ↵: they are its tab and its line break, however they are written.
import { ESCAPABLE } from "@agentic-office/contracts/marks";
import { expect, test } from "vitest";
import { plain, words as wordsOf } from "./index.ts";
import { changed, linesOf } from "./testing/calls.ts";
import { field, HEADING, ITEM, link, para, partOf, run, table, word } from "./testing/word.ts";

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

const typed = [...signs, ...starts];
const escaped = (l: string): string => l.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
/** The words of each paragraph as the file holds them. */
const held = (file: Uint8Array): (string | undefined)[] => [...partOf(file).matchAll(/<w:p[ >].*?<\/w:p>/gsu)].map(([x]) => [...x.matchAll(/<w:t(?: [^>]*)?>([^<]*)</gu)].map((m) => m[1]).join(""));

test("words written by plain are those words in a paragraph, a heading, an item and a cell, on its line and on a new one", async () => {
  const kinds: readonly (readonly [string, (t: string) => string, (t: string) => string])[] = [
    ["a paragraph", (t) => para(run(t)), (t) => t],
    ["a heading", (t) => para(run(t), { props: HEADING }), (t) => `# ${t}`],
    ["an item", (t) => para(run(t), { props: ITEM }), (t) => `- ${t}`],
    ["a cell", (t) => table([[t, "Gig"]]) + para(run("Then.")), (t) => `| ${t} | Gig |`],
  ];
  for (const [kind, made, line] of kinds) {
    // A line of the kind for each of the words: every one of them written over, and a new one put after it.
    const was = word(typed.map((_, k) => made(`Berth ${k}`)).join("") + para(run("The end.")));
    const at = (await linesOf(was)).filter((l) => l.text.includes("Berth"));
    const over = await changed(was, at.map((l, k) => ({ line: l.line, text: line(plain(typed[k] ?? "")) })));
    const beside = await changed(was, at.map((l, k) => ({ after: l.line, text: line(plain(typed[k] ?? "")) })));
    expect([kind, held(over.file).filter((t) => t !== "Gig" && t !== "Then.").slice(0, -1)]).toEqual([kind, typed.map(escaped)]);
    expect([kind, held(beside.file).filter((t) => t !== "Gig" && t !== "Then." && !/^Berth \d+$/u.test(t ?? "")).slice(0, -1)]).toEqual([kind, typed.map(escaped)]);
    const like = (text: string): string => /^(?:#+ |- |\| )?(?:⟨[^⟩]*⟩ )?/u.exec(text)?.[0].replace(/\d+/u, "n") ?? "";
    const [now, more] = [await linesOf(over.file), await linesOf(beside.file)];
    expect([kind, now.length, more.length]).toEqual([kind, (await linesOf(was)).length, (await linesOf(was)).length + typed.length]);
    expect(new Set([...now, ...more].filter((l) => typed.some((t) => l.text.includes(plain(t))) || /Berth \d/u.test(l.text)).map((l) => like(l.text))), kind).toEqual(new Set([like(at[0]?.text ?? "")]));
  }
});

test("words gives back what was given to plain in any kind of line", () => {
  const kinds: readonly (readonly [(t: string) => string, (t: string) => string])[] = [
    [(t) => t, (t) => t],
    [(t) => `[centered · 6 pt after] ${t}`, (t) => t],
    [(t) => `## ⟨2.1⟩ ${t}`, (t) => t],
    [(t) => `  - ⟨(a)⟩ ${t}`, (t) => t],
    [(t) => `| Berth | [centered] ${t} ¶ ${t} | 4 |`, (t) => `Berth\t${t}\n${t}\t4`],
    [(t) => `[section 1 · first-page header · Arial 9 pt] [Header] ${t}`, (t) => t],
    [(t) => `[^1]: ${t}`, (t) => t],
  ];
  for (const [written, read] of kinds) for (const t of [...typed, "Berth\t4"]) expect(wordsOf(written(plain(t)))).toBe(read(t));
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
