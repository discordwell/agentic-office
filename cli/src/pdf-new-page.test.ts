// A line `new page` in a PDF's page-order.md puts a blank page there, of the size of the page beside it or as the line
// says; its words are then lines of its file, a contents entry among them with its page number at the text's right
// side. The file's own pages, their tags and bookmarks stay as they were.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { besides, folderLines, removeFolders, textPdf } from "./testing/page-files.ts";
import { inkOf, linesMade, printedText, printedWords, wordAt } from "./testing/printed-words.ts";

afterEach(removeFolders);

const survey = (catalog = "", more: readonly string[] = []): string =>
  besides({
    "Mere survey.pdf": textPdf(
      [
        { lines: ["Where the reeds stand", "Counted in the second week of June."], keys: catalog === "" ? "" : " /StructParents 0" },
        { lines: ["Soundings at the sluice"], size: [842, 595] },
      ],
      catalog,
      more,
    ),
  })["Mere survey.pdf"] ?? "";

const order = (file: string): string => join(`${file}.ao`, "page-order.md");

/** `file` opened, its page lines put through `edit`, and saved: the save's answer. */
async function pagesMade(file: string, edit: (lines: string[]) => string[]): Promise<{ readonly exit: number; readonly text: string }> {
  await runAo(["open", file], {});
  const lines = edit(folderLines(file, "page-order.md").filter((l) => l.startsWith("{")));
  rmSync(order(file));
  writeFileSync(order(file), `${lines.join("\n")}\n`);
  return runAo(["save", file], {});
}
const listed = (file: string): string[] =>
  folderLines(file, "page-order.md").flatMap((l) => (l.startsWith("{") ? [l.replace(/^\{\w+\} /u, "")] : []));

describe("new page in page-order.md", () => {
  it("adds a blank page of the size of the page beside it, and says where its words go", async () => {
    const file = survey();
    const save = await pagesMade(file, ([one = "", two = ""]) => ["new page", one, two, "new page"]);
    expect(save.exit).toBe(0);
    expect(listed(file)).toEqual([
      "page 1 · Letter portrait · blank",
      expect.stringMatching(/^page 2 · Letter portrait · 11 words/u),
      expect.stringMatching(/^page 3 · A4 landscape · 4 words/u),
      "page 4 · A4 landscape · blank",
    ]);
    expect(save.text).toContain("In order now: page 1 is new and blank, pages 2-3 were its pages 1-2 and page 4 is new and blank.");
    expect(save.text).toMatch(/pages\/01\.md and pages\/04\.md/u);
  });

  it("takes the paper and the way up the line says", async () => {
    const file = survey();
    const save = await pagesMade(file, (l) => ["new page · A4 · landscape", ...l, "a new blank page · Letter, portrait"]);
    expect(save.exit).toBe(0);
    expect([listed(file)[0], listed(file)[3]]).toEqual(["page 1 · A4 landscape · blank", "page 4 · Letter portrait · blank"]);
  });

  it("is refused with words after it, with the two steps that put them there", async () => {
    const file = survey();
    const before = readFileSync(file);
    const save = await pagesMade(file, (l) => ["new page: Contents", ...l]);
    expect(save.exit).toBe(1);
    expect(save.text).toMatch(/line 1 .*comes in blank: write `new page`.*pages\/NN\.md/u);
    expect(readFileSync(file).equals(before)).toBe(true);
  });

  it("keeps the file's tags and a bookmark's page", async () => {
    // Two pages: the bodies after the font start at 4 + 2 × 2.
    const file = survey(" /MarkInfo << /Marked true >> /StructTreeRoot 8 0 R /Outlines 9 0 R", [
      "<< /Type /StructTreeRoot /K [] /ParentTree << /Nums [0 []] >> >>",
      "<< /Type /Outlines /First 10 0 R /Last 10 0 R /Count 1 >>",
      "<< /Title (Soundings) /Parent 9 0 R /Dest [4 0 R /Fit] >>",
    ]);
    const save = await pagesMade(file, (l) => ["new page", ...l]);
    expect(save.exit).toBe(0);
    expect(save.text).not.toContain("not tagged");
    const bytes = readFileSync(file, "latin1");
    expect([/\/StructTreeRoot \d+ 0 R/u, /\/StructParents 0/u].map((r) => r.test(bytes))).toEqual([true, true]);
    const third = /\/Kids \[\d+ 0 R \d+ 0 R (\d+ 0 R)\]/u.exec(bytes)?.[1];
    expect(/\/Dest \[(\d+ 0 R) \/Fit\]/u.exec(bytes)?.[1]).toBe(third);
  });
});

describe("a contents page", () => {
  it("has its entries' numbers at the text's right side, dots up to them, and is taken back by undo", async () => {
    const file = survey();
    await pagesMade(file, (l) => ["new page", ...l]);
    const blank = readFileSync(file);
    const save = await linesMade(file, (l) => [...l.filter((x) => x !== "(no text)"), "# Contents", "Where the reeds stand | 2", "Soundings | 13"]);
    expect(save.exit).toBe(0);
    const [title, first, second, two, thirteen] = [
      await wordAt(file, "Contents"),
      await wordAt(file, "Where"),
      await wordAt(file, "Soundings"),
      await wordAt(file, "2"),
      await wordAt(file, "13"),
    ];
    for (const w of [title, first, second]) expect(Math.abs(w.x0 - 72)).toBeLessThan(0.5);
    expect(title.size).toBeGreaterThan(first.size);
    expect([two.y, thirteen.y]).toEqual([first.y, second.y]);
    // A Letter page's text is an inch from either side.
    for (const n of [two, thirteen]) expect(Math.abs(n.x1 - 540)).toBeLessThan(1.5);
    const dots = (await printedWords(file)).filter((w) => /^\.+$/u.test(w.text));
    const [upper, lower] = [first.y, second.y].map((y) => dots.filter((d) => d.y === y));
    expect(upper?.length).toBeGreaterThan(10);
    // The dots of one entry stand over those of the next.
    expect(upper?.every((d) => lower?.some((e) => Math.abs(d.x0 - e.x0) < 0.2))).toBe(true);
    expect(await inkOf(file, { x0: 300, top: first.y - 4, x1: 480, bottom: first.y + 2 })).toBeGreaterThan(0.01);
    expect(folderLines(file, "pages/01.md").join("\n")).toMatch(/Where the reeds stand[ .|]*2\n(?:.*\n)*.*Soundings[ .|]*13/u);
    expect((await runAo(["undo", file], {})).exit).toBe(0);
    expect(readFileSync(file).equals(blank)).toBe(true);
  });

  it("goes on an entry added later as those before it", async () => {
    const file = survey();
    await pagesMade(file, (l) => ["new page", ...l]);
    await linesMade(file, (l) => [...l, "# Contents", "Where the reeds stand | 2"]);
    const save = await linesMade(file, (l) => [...l, "Soundings at the sluice | 13"]);
    expect(save.exit).toBe(0);
    const [two, last] = [await wordAt(file, "2"), await wordAt(file, "13")];
    expect(Math.abs(two.x1 - last.x1)).toBeLessThan(1);
    expect(last.y).toBeGreaterThan(two.y + 8);
  });

  it("holds a cover's lines in the middle", async () => {
    const file = survey();
    await pagesMade(file, (l) => ["new page", ...l]);
    const save = await linesMade(file, (l) => [...l, "{35% down, centred, 28 pt} # Mere survey", "{centred} June"]);
    expect(save.exit).toBe(0);
    expect(await printedText(file)).toBe("Mere survey June");
    const june = await wordAt(file, "June");
    expect(Math.abs((june.x0 + june.x1) / 2 - 306)).toBeLessThan(1);
  });

  it("is no table: a line of other cells is refused with a way", async () => {
    const file = survey();
    const save = await linesMade(file, (l) => [...l, "North bank | 14 stems | 0.4 m"]);
    expect(save.exit).toBe(1);
    expect(save.text).toMatch(/pages\/01\.md line \d+: .*cells.*\{N% down, N% across\}/u);
  });
});
