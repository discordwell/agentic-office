// What ao look says of each page: a page's words leave out its header and footer and name the lines that open and
// close it, so a reader can tell whether a block fits without the file's XML.
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { bodyLinesIn, bodyLinesOf, changedPages, folderLines, pageAnchors } from "./page-lines.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const PAGES = [
  {
    page: 1,
    lines: [
      "Riverside Homeowners | Bylaws",
      "Article 1. Name.",
      "The name is Riverside.",
      "Page 1 of 3",
    ],
  },
  {
    page: 2,
    lines: [
      "Riverside Homeowners | Bylaws",
      "Article 2. Board.",
      "The Board has seven members.",
      "Page 2 of 3",
    ],
  },
  { page: 3, lines: ["Riverside Homeowners | Bylaws", "Article 3. Dues.", "Page 3 of 3"] },
];

describe("ao look's pages", () => {
  it("a page's words leave out the header and footer lines most pages repeat, page numbers too", () => {
    expect(bodyLinesOf(PAGES)).toEqual([
      ["Article 1. Name.", "The name is Riverside."],
      ["Article 2. Board.", "The Board has seven members."],
      ["Article 3. Dues."],
    ]);
  });

  it("lines of one pattern that fill each page are its words, and each page names its own first and last", () => {
    const entry = (n: number): string =>
      `Entry ${n}: hive ${n} was opened and the frames were put back in their box.`;
    const page = (n: number, entries: readonly number[]) => ({
      page: n,
      lines: ["Hive log", ...entries.map(entry), `Page ${n}`],
      feet: [0.05, ...entries.map((_, k) => 0.1 + k * 0.02), 0.95],
    });
    const body = bodyLinesOf([page(1, [1, 2, 3, 4]), page(2, [5, 6, 7, 8]), page(3, [9, 10])]);
    expect(body[1]).toEqual([5, 6, 7, 8].map(entry));
    expect(body[2]).toEqual([9, 10].map(entry));
    const folder = join(dirname(written("seed.txt", new Uint8Array())), "Hive log.docx.ao");
    mkdirSync(folder, { recursive: true });
    const lines = Array.from({ length: 10 }, (_, k) => `{aaaaa${k}} ${entry(k + 1)}`);
    writeFileSync(join(folder, "body.md"), lines.join("\n"));
    expect(pageAnchors(body, folderLines(folder))).toEqual([
      "{aaaaa0} to {aaaaa3}",
      "{aaaaa4} to {aaaaa7}",
      "{aaaaa8} to {aaaaa9}",
    ]);
  });

  it("a page names the anchors of the folder lines it opens and closes with, and a changed page is said", () => {
    const folder = join(dirname(written("seed.txt", new Uint8Array())), "Bylaws.docx.ao");
    mkdirSync(join(folder, ".state"), { recursive: true });
    writeFileSync(
      join(folder, "body.md"),
      [
        "{aaaaa1} ## Article 1. Name.",
        "{aaaaa2} The name is Riverside.",
        "{aaaaa3} ## Article 2. Board.",
        "{aaaaa4} [Times New Roman 12 pt] The Board has **seven** members.",
        "{aaaaa5} ## Article 3. Dues.",
      ].join("\n"),
    );
    const body = bodyLinesOf(PAGES);
    expect(pageAnchors(body, folderLines(folder))).toEqual([
      "{aaaaa1} to {aaaaa2}",
      "{aaaaa3} to {aaaaa4}",
      "{aaaaa5}",
    ]);
    const state = join(folder, ".state");
    expect(changedPages(state, body, true)).toEqual([false, false, false]);
    const later = [
      body[0] ?? [],
      ["Article 2. Board.", "The Board has nine members."],
      body[2] ?? [],
    ];
    expect(changedPages(state, later, true)).toEqual([false, true, false]);
  });
});

describe("the folder's lines", () => {
  const BODY = ["{aaaaa1} # Tides", "{aaaaa2} The slack lasts an hour."];

  it("are read once from the same texts, and anew once a word or a style of theirs changes", () => {
    const lines = bodyLinesIn(BODY, "# page break before");
    expect(bodyLinesIn([...BODY], "# page break before")).toBe(lines);
    expect(lines.map((l) => l.pageBreak === true)).toEqual([true, false]);
    expect(bodyLinesIn(BODY, "# keep with next").map((l) => l.pageBreak === true)).toEqual([false, false]);
    expect(bodyLinesIn([BODY[0] ?? "", "{aaaaa2} The slack lasts two hours."])[1]?.words).toBe("the slack lasts two hours");
  });
});
