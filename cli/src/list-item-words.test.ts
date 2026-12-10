// An item's words are its words, whatever they start with, where its line keeps the number it shows, ⟨1.⟩: an initial
// ("E. coli", "A. Smith"), or a clause's own letter written again after a clause went or came. The item stays in its
// list, the items after it keep their numbers, and the file gains no list. Items numbered by their style, as Word
// writes List Number and List Bullet. So too a plain paragraph whose words start with the number its author typed.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, reopenedLines } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const para = (text: string, style?: string): string =>
  `<w:p>${style === undefined ? "" : `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>`}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

const CLAUSES = [
  "(a) The Supplier shall deliver the goods by the agreed date.",
  "(b) The Buyer shall pay within thirty days.",
  "(c) Either party may end this agreement in writing.",
];
const RULES = ["Bacteria die above 70 °C.", "Wash your hands first.", "Keep raw meat apart."];
const DUTIES = ["The manager checks the stock.", "The cook orders the food."];

/** Clauses lettered in their words in a numbered list, then bulleted rules, then numbered duties in the same list. */
const terms = (): string =>
  wordFile(
    "Terms.docx",
    [
      para("Terms", "Heading1"),
      ...CLAUSES.map((c) => para(c, "ListNumber")),
      para("Kitchen rules", "Heading1"),
      ...RULES.map((r) => para(r, "ListBullet")),
      para("Who does what", "Heading1"),
      ...DUTIES.map((d) => para(d, "ListNumber")),
      para("Closing words."),
    ].join(""),
  );

/** Each item line, less its anchor and its tag, in order. */
const items = (lines: readonly string[]): string[] =>
  lines.flatMap((l) => {
    const m = /^\{[0-9a-z]{6}\} (?:\[[^\]]*\] )?(- ⟨[^⟩]*⟩ .*)$/u.exec(l);
    return m?.[1] === undefined ? [] : [m[1]];
  });

const numbering = (file: string): string => mainXml(file, "/word/numbering.xml");

const each =
  (f: (l: string) => string) =>
  (ls: string[]): string[] =>
    ls.map(f);

describe("words at an item's start, after the number it shows", () => {
  it.each([
    ["an initial on a bulleted item", each((l) => l.replace("Bacteria die", "E. coli dies"))],
    ["an initial on a numbered item", each((l) => l.replace("The manager", "A. Smith"))],
    [
      "clause letters written on",
      each((l) => l.replace("(b) The Buyer", "(c) The Buyer").replace("(c) Either", "(d) Either")),
    ],
  ])("stay words: %s", async (_, edit) => {
    const file = terms();
    const was = numbering(file);
    await runAo(["open", file], {});
    const before: string[] = [];
    editBody(file, (ls) => {
      before.push(...ls);
      return edit(ls);
    });
    const r = await runAo(["save", file], {});
    expect(r.exit).toBe(0);
    expect(items(await reopenedLines(file))).toEqual(items(edit(before)));
    expect(numbering(file)).toBe(was);
  });

  it("stay words where a clause went and those after it were lettered again", async () => {
    const file = terms();
    const was = numbering(file);
    await runAo(["open", file], {});
    editBody(file, (ls) =>
      ls
        .filter((l) => !l.includes("(a) The Supplier"))
        .map((l) =>
          l.replace("(b) The Buyer", "(a) The Buyer").replace("(c) Either", "(b) Either"),
        ),
    );
    expect((await runAo(["save", file], {})).exit).toBe(0);
    // One list numbered by the style, one item fewer: the clauses 1. and 2., the duties after them 3. and 4.
    expect(items(await reopenedLines(file))).toEqual([
      "- ⟨1.⟩ (a) The Buyer shall pay within thirty days.",
      "- ⟨2.⟩ (b) Either party may end this agreement in writing.",
      ...RULES.map((w) => `- ⟨•⟩ ${w}`),
      ...DUTIES.map((w, k) => `- ⟨${k + 3}.⟩ ${w}`),
    ]);
    expect(numbering(file)).toBe(was);
  });
});

it("a clause numbered by hand in its words, numbered again, keeps its number as words and stays a paragraph", async () => {
  const CLAUSE = [
    "1. Scope of the work.",
    "2. Payment within thirty days.",
    "3. Notices in writing.",
  ];
  const file = wordFile("Agreement.docx", CLAUSE.map((c) => para(c)).join(""));
  const was = numbering(file);
  await runAo(["open", file], {});
  editBody(
    file,
    each((l) => l.replace("2. Payment", "3. Payment").replace("3. Notices", "4. Notices")),
  );
  expect((await runAo(["save", file], {})).exit).toBe(0);
  const lines = (await reopenedLines(file)).map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));
  expect(lines.filter((l) => /Scope|Payment|Notices/u.test(l))).toEqual([
    "1. Scope of the work.",
    "3. Payment within thirty days.",
    "4. Notices in writing.",
  ]);
  expect(numbering(file)).toBe(was);
});
