// A section too long for one body file is split over several, "01-kiln-log.md", "01-kiln-log.2.md" and on past
// "01-kiln-log.10.md", whose names sorted as plain text are not the document's order. ao look still names the lines
// each page opens and closes with, and still sees a page that holds only a section's end; a save's receipt names the
// files in the document's order.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyFiles, bodyLines, inserted, removeCopies } from "./testing/files.ts";
import { drawing, para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const GLAZE = ["ash", "celadon", "slip", "salt", "tin", "iron", "cobalt"];
const POT = ["bowl", "jug", "tile", "crock", "plate"];
/** Batch `k` in the two lines a page draws it in, each with words of its own. */
const batch = (k: number): [string, string] => [
  `Batch ${k} took the ${GLAZE[k % 7] ?? ""} ${POT[k % 5] ?? ""} up slowly, was held at top heat`,
  `until the cones bent, and left the ${POT[k % 5] ?? ""} with its ${GLAZE[k % 7] ?? ""} glaze on shelf ${k}.`,
];
const COUNT = 1200;
const HEAD = "Kiln log";
const NEXT = "Clay store";
const LAST = "The clay is kept damp under sacking.";
const LOG = [
  para(HEAD, "Heading1"),
  ...Array.from({ length: COUNT }, (_, i) => para(batch(i + 1).join(" "))),
  para(NEXT, "Heading1"),
  para(LAST),
].join("");

const anchorOf = (file: string, words: string): string =>
  /^\{([0-9a-z]{6})\}/u.exec(bodyLines(file).find((l) => l.includes(words)) ?? "")?.[1] ?? "";

async function opened(): Promise<string> {
  const file = wordFile("Kiln.docx", LOG);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}

describe("a section split over more than ten body files", () => {
  it("has each drawn page's own first and last lines named by ao look", async () => {
    const file = await opened();
    const pages = [
      [HEAD, ...batch(1), ...batch(2)],
      [...batch(3), ...batch(400)],
      [...batch(401), ...batch(COUNT - 2)],
      [...batch(COUNT - 1), ...batch(COUNT)],
      [NEXT, LAST],
    ];
    const { text } = await runAo(["look", file], drawing(pages));
    const at = (words: string): string => `{${anchorOf(file, words)}}`;
    for (const [i, p] of pages.entries())
      expect(text).toContain(
        `page ${i + 1} · ${at(p[0] ?? "")} to ${at(p.at(-1) ?? "")}: ${(p[0] ?? "").slice(0, 8)}`,
      );
    expect(text).toContain(`page 4: it holds only the end of the section ${at(HEAD)}, 4 lines`);
  });

  it("has its files named in the document's order by the receipt of a save that moves lines between them", async () => {
    const file = await opened();
    const path = join(`${file}.ao`, "body/01-kiln-log.md");
    const more = "One more batch was begun late, so the kiln was left shut until the day after.";
    writeFileSync(
      path,
      inserted(batch(4)[1], ...Array.from({ length: 20 }, () => more))(
        readFileSync(path, "utf8").split("\n"),
      ).join("\n"),
    );
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    const anew = saved.text.split("\n").find((l) => l.startsWith("Read again")) ?? "";
    const parts = bodyFiles(file).filter((f) => f.startsWith("body/01-")).length;
    expect(parts).toBeGreaterThan(10);
    expect(anew.match(/body\/01-[^,]*?\.md/gu)).toEqual([
      "body/01-kiln-log.md",
      ...Array.from({ length: parts - 1 }, (_, i) => `body/01-kiln-log.${i + 2}.md`),
    ]);
  });
});
