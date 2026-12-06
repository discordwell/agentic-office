// What ao look says of each page: a page's words leave out its header and footer and name the lines that open and
// close it, so a reader can tell whether a block fits without the file's XML.
import { mkdirSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { bodyLinesOf, changedPages, folderLines, pageAnchors } from "./page-lines.ts";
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
