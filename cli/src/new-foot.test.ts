// A document ao new made that runs past one page has its pages numbered at the foot, as 2 / 3, where nobody wrote a
// footer or a page number, and none once it is one page again. A footer the agent writes takes that one's place, and a
// footer taken out stays out. A document of one page has none, and neither has one another program made.
import { existsSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { editBody, removeCopies, written } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const WORDS = [
  "The orchard was planted in the wet spring.",
  "Four rows were lost to canker by the third year.",
  "The press is lent to anyone who brings a cart.",
];
const pages = (n: number): string[][] => WORDS.slice(0, n).map((w) => [w]);
const footPath = (file: string): string => join(`${file}.ao`, "header-footer.md");
const foot = (file: string): string[] =>
  readFileSync(footPath(file), "utf8")
    .split("\n")
    .filter((l) => l !== "");
const OURS = (count: number): RegExp =>
  new RegExp(`^\\{\\w{6}\\} \\[section 1 · footer · centered\\] ⟦field PAGE: "1"⟧ / ⟦field NUMPAGES: "${count}"⟧$`, "u");
/** The words and field codes of the footer the last section shows, "" for no footer. */
function footer(file: string): string {
  const id = [...mainXml(file).matchAll(/<w:footerReference w:type="default" r:id="([^"]+)"/gu)].at(-1)?.[1];
  if (id === undefined) return "";
  const rel = new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`, "u").exec(mainXml(file, "/word/_rels/document.xml.rels"))?.[0];
  const xml = mainXml(file, `/word/${/Target="([^"]+)"/u.exec(rel ?? "")?.[1]}`);
  return [...xml.matchAll(/<w:(?:t|instrText)\b[^>]*>([^<]*)</gu)].map((m) => m[1]).join("");
}

/** A new file of ao's saved with `lines`, whose pages are drawn as `n`. */
async function orchard(n: number): Promise<{ readonly file: string; readonly text: string }> {
  const file = written("Orchard.docx", new Uint8Array());
  rmSync(file);
  expect((await runAo(["new", file], {})).exit).toBe(0);
  editBody(file, (ls) => [
    `${(ls[0] ?? "").trim()} ${WORDS[0]}`,
    ...WORDS.slice(1),
    ...ls.filter((l) => l.includes("⟦end of")),
  ]);
  const saved = await runAo(["save", file], drawing(pages(n)));
  expect(saved.exit, saved.text).toBe(0);
  return { file, text: saved.text };
}
async function again(file: string, n: number): Promise<string> {
  editBody(file, (ls) => ls.map((l) => (l.includes("The press") ? `${l} It is cleaned after.` : l)));
  const saved = await runAo(["save", file], drawing(pages(n)));
  expect(saved.exit, saved.text).toBe(0);
  return saved.text;
}

describe("a document ao new made", () => {
  it("has its pages numbered at the foot once it has more than one, and says so once", async () => {
    const { file, text } = await orchard(3);
    expect(foot(file)).toEqual([expect.stringMatching(OURS(3))]);
    expect(footer(file)).toMatch(/PAGE .*1 \/ .*NUMPAGES .*3$/u);
    expect(text).toContain('Its 3 pages are numbered at the foot, as "2 / 3"');
    expect(await again(file, 3)).not.toContain("numbered at the foot");
    expect(foot(file)).toEqual([expect.stringMatching(OURS(3))]);
  });

  it("has none on one page, nor where nothing lays its pages out", async () => {
    const one = await orchard(1);
    expect(foot(one.file)).toEqual([]);
    expect(one.text).not.toContain("numbered");
    const file = written("Loft.docx", new Uint8Array());
    rmSync(file);
    await runAo(["new", file], {});
    editBody(file, (ls) => [...WORDS, ...ls.filter((l) => l.includes("⟦end of"))]);
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(foot(file)).toEqual([]);
  });

  it("loses the numbers once it is one page again, and has them again past it", async () => {
    const { file } = await orchard(2);
    expect(footer(file)).toMatch(/2$/u);
    expect(await again(file, 1)).toContain("It is one page now");
    expect(footer(file)).toBe("");
    expect(await again(file, 3)).toContain("numbered at the foot");
    expect(foot(file)).toEqual([expect.stringMatching(OURS(3))]);
  });

  it("keeps a footer written with its text, with a page number or without", async () => {
    for (const words of ["Orchard notes · page ⟦field PAGE⟧", "For the members"]) {
      const file = written("Orchard.docx", new Uint8Array());
      rmSync(file);
      await runAo(["new", file], {});
      editBody(file, (ls) => [...WORDS, ...ls.filter((l) => l.includes("⟦end of"))]);
      writeFileSync(footPath(file), `[section 1 · footer] ${words}\n`);
      const saved = await runAo(["save", file], drawing(pages(3)));
      expect(saved.exit, saved.text).toBe(0);
      expect(saved.text).not.toContain("numbered at the foot");
      expect(foot(file)).toHaveLength(1);
      expect(footer(file)).toMatch(words.startsWith("For") ? /^For the members$/u : /^Orchard notes · page/u);
    }
  });

  it.each([
    ["in place of ao's", (): string => ""],
    ["under ao's", (l: string): string => `${l}\n`],
  ])("takes a footer written later, %s", async (_, kept) => {
    const { file } = await orchard(3);
    writeFileSync(footPath(file), `${kept(foot(file)[0] ?? "")}[section 1 · footer] Orchard notes, sheet ⟦field PAGE⟧\n`);
    const saved = await runAo(["save", file], drawing(pages(3)));
    expect(saved.exit, saved.text).toBe(0);
    expect(footer(file)).toMatch(/^Orchard notes, sheet /u);
    expect(footer(file)).not.toContain("NUMPAGES");
    await again(file, 3);
    expect(footer(file)).not.toContain("NUMPAGES");
  });

  it("takes a footer written once it is one page again", async () => {
    const { file } = await orchard(2);
    await again(file, 1);
    writeFileSync(footPath(file), "[section 1 · footer] For the members\n");
    const saved = await runAo(["save", file], drawing(pages(1)));
    expect(saved.exit, saved.text).toBe(0);
    expect(footer(file)).toBe("For the members");
    expect(await again(file, 3)).not.toContain("numbered at the foot");
    expect(footer(file)).toBe("For the members");
  });

  it("has its numbers on every section, and none on any once it is one page again", async () => {
    const { file } = await orchard(2);
    editBody(file, (ls) => ls.flatMap((l) => (l.includes("Four rows") ? [l, "⟦section break · next page⟧"] : [l])));
    const saved = await runAo(["save", file], drawing(pages(3)));
    expect(saved.exit, saved.text).toBe(0);
    expect(foot(file)).toEqual([expect.stringMatching(/ \[sections 1, 2 · footer · centered\] .*NUMPAGES: "3"⟧$/u)]);
    expect(await again(file, 1)).toContain("It is one page now");
    expect(footer(file)).toBe("");
  });

  it("has no footer again once its line is taken out", async () => {
    const { file } = await orchard(3);
    writeFileSync(footPath(file), "");
    expect((await runAo(["save", file], drawing(pages(3)))).exit).toBe(0);
    expect(await again(file, 3)).not.toContain("numbered at the foot");
    expect(footer(file)).toBe("");
  });

  it("is as it was before the save after ao undo, and the next save numbers it", async () => {
    const { file } = await orchard(1);
    const was = readFileSync(file);
    await again(file, 3);
    expect(footer(file)).toMatch(/3$/u);
    expect((await runAo(["undo", file], {})).exit).toBe(0);
    expect(readFileSync(file).equals(was)).toBe(true);
    await again(file, 3);
    expect(footer(file)).toMatch(/3$/u);
  });
});

it("a document of another program's has no footer it did not have", async () => {
  const file = wordFile("Orchard.docx", WORDS.map((w) => `<w:p><w:r><w:t>${w}</w:t></w:r></w:p>`).join(""));
  await runAo(["open", file], {});
  await again(file, 3);
  expect(existsSync(footPath(file)) ? foot(file) : []).toEqual([]);
});
