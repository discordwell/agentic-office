// A new table in the save that turns or resizes the page it stands on is fitted to the page as the save leaves it: its
// columns share that page's text, and the receipt says of its longest words only what is so there, where the save
// measured the page the file had and then stretched the columns.
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { p, r } from "./testing/pond.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

// Its longest words need more room than a portrait page's text and less than a landscape one's.
const TABLE = [
  "| Baker | Oven | Loaves | Remark | Contact | Holiday |",
  "| Representative | Northernmost | 12 | Misunderstanding | Correspondence | Straightforwardness |",
];
const PORTRAIT = "[A4 portrait · margins 72 pt] ⟦section break · next page⟧";
const isEnd = (l: string): boolean => l.includes("⟦end of");

/** The receipt of a save that types `lines` at the body's end, and turns its last page where `turned`. */
async function added(lines: readonly string[], turned: boolean, ...flags: string[]) {
  const file = wordFile("Ovens.docx", p(r("Ovens.")) + p(r("Two are in use.")));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  expect(bodyLines(file).find(isEnd)).toContain("portrait");
  editBody(file, (ls) =>
    ls.flatMap((l) => (isEnd(l) ? [...lines, turned ? l.replace("portrait", "landscape") : l] : [l])),
  );
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  const line = bodyLines(file).find((l) => l.includes("⟦table")) ?? "";
  const widths = [...(/widths ([^·\]]*)/u.exec(line)?.[1] ?? "").matchAll(/([\d.]+) pt/gu)];
  return { text: out.text, widths: widths.map((w) => Number(w[1])) };
}
const sum = (xs: readonly number[]): number => xs.reduce((a, b) => a + b, 0);

it.each([
  ["the section it stands in", TABLE],
  ["a new section after a break of the same save", [PORTRAIT, "# Annex", ...TABLE]],
])("a table is fitted to %s as the save turns it", async (_, lines) => {
  for (const flags of [[], ["--track"]]) {
    const { text, widths } = await added(lines, true, ...flags);
    expect(text).not.toContain("more than the text width");
    expect(Math.abs(sum(widths) - 698)).toBeLessThan(6);
    // The column of the longest word is the widest: the words set the widths, not a stretch of narrower columns.
    expect(Math.max(...widths)).toBe(widths[5]);
  }
});

it("a table on a page the save leaves is told of its words as before", async () => {
  const { text, widths } = await added(TABLE, false);
  expect(text).toContain("more than the text width");
  expect(sum(widths)).toBeLessThan(460);
});
