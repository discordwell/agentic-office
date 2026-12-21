// A line numbered by hand between a list's items, "2A. …" after the item ⟨2.⟩, stands in the list with its typed
// number and the list's indent, and the items after it keep their numbers: "2A. …" came out flush left with no word
// said, and "- 2A. …" took the number 3 while the receipt called every other block unchanged. A save that does change
// items' numbers names them.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (t: string): string => `<w:p><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p>`;
const STEPS = ["Cut the cloth.", "Thread the needle.", "Wind the bobbin.", "Press the seam."];
const NEW = "Sew the button.";

/** The folder's lines without their anchors. */
const lines = (file: string): string[] =>
  bodyLines(file).map((l) => l.replace(/^\{[0-9a-z]{6}\} /u, ""));
async function save(file: string, ...flags: string[]): Promise<string> {
  const out = await runAo(["save", file, ...flags], {});
  expect(out.exit, out.text).toBe(0);
  return out.text;
}
/** `typed` written after the line that ends with `after`, and saved: the receipt. */
async function typedAfter(file: string, after: string, typed: readonly string[], ...flags: string[]) {
  editBody(file, (ls) => ls.flatMap((l) => (l.endsWith(after) ? [l, ...typed] : [l])));
  return save(file, ...flags);
}

/** A file whose four steps are the items 1. to 4. of a numbered list, a plain line after them, its folder open. */
async function listed(): Promise<string> {
  const file = wordFile("Thimble card.docx", ["Sewing", ...STEPS, "Done."].map(p).join(""));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, (ls) =>
    ls.map((l) => STEPS.reduce((s, words, k) => s.replace(words, `${k + 1}. ${words}`), l)),
  );
  await save(file);
  expect(items(file)).toEqual(STEPS.map((s, k) => `- ⟨${k + 1}.⟩ ${s}`));
  return file;
}
const items = (file: string): string[] => lines(file).filter((l) => l.startsWith("- ⟨"));

/** The paragraph properties of the paragraph that holds `words`, and its words with tabs. */
function paragraph(file: string, words: string): { props: string; text: string } {
  const xml = [...mainXml(file).matchAll(/<w:p(?: [^>]*)?>[\s\S]*?<\/w:p>/gu)]
    .map(([x]) => x)
    .find((x) => x.includes(words));
  const props = /<w:pPr>[\s\S]*?<\/w:pPr>/u.exec(xml ?? "")?.[0] ?? "";
  const text = (xml ?? "").replace(props, "").replace(/<w:tab\/>/gu, "\t").replace(/<[^>]+>/gu, "");
  return { props, text };
}
/** That paragraph is no item, its indent the list's own: 18 pt, its first line hung back as far. */
function standsInList(file: string, words: string): void {
  const { props } = paragraph(file, words);
  expect(props).toContain('<w:ind w:left="360" w:hanging="360"/>');
  expect(props).not.toMatch(/<w:numId w:val="[1-9]/u);
}
const KEPT = STEPS.map((s, k) => `- ⟨${k + 1}.⟩ ${s}`);

describe("a line numbered by hand between a list's items", () => {
  for (const flags of [[], ["--track"]])
    for (const [typed, number] of [
      [`2A. ${NEW}`, "2A."],
      [`- 2A. ${NEW}`, "2A."],
      [`- 2A ${NEW}`, "2A"],
    ] as const)
      it(`keeps its number, the list's indent and the later items' numbers, typed "${typed}"${flags.length > 0 ? ", tracked" : ""}`, async () => {
        const file = await listed();
        const text = await typedAfter(file, STEPS[1] ?? "", [typed], ...flags);
        expect(items(file)).toEqual(KEPT);
        expect(paragraph(file, NEW).text).toBe(`${number}\t${NEW}`);
        standsInList(file, NEW);
        expect(text).toContain("Proven unchanged: every other block,");
        expect(text).not.toContain("changed the numbers");
      });

  it("goes on as 2B in the same save, and as 2C in the next", async () => {
    const file = await listed();
    await typedAfter(file, STEPS[1] ?? "", [`2A. ${NEW}`, "2B. Sew the other button."]);
    await typedAfter(file, "Sew the other button.", ["2C. Sew the last button."]);
    expect(items(file)).toEqual(KEPT);
    for (const words of [NEW, "Sew the other button.", "Sew the last button."])
      standsInList(file, words);
    expect(paragraph(file, "Sew the last button.").text).toBe("2C.\tSew the last button.");
  });

  it("stands in a list typed whole in the same save", async () => {
    const file = wordFile("Thimble card.docx", p("Sewing"));
    expect((await runAo(["open", file], {})).exit).toBe(0);
    const typed = ["1. Cut the cloth.", "2. Thread the needle.", `2A. ${NEW}`, "3. Wind the bobbin."];
    await typedAfter(file, "Sewing", typed);
    expect(items(file)).toEqual(KEPT.slice(0, 3));
    standsInList(file, NEW);
  });

  it("gives a plain line written later neither its style nor its indent", async () => {
    const file = await listed();
    await typedAfter(file, STEPS[1] ?? "", [`2A. ${NEW}`, "2B. Sew the other button.", "2C. Sew the last button."]);
    await typedAfter(file, "Done.", ["Put the box away."]);
    expect(paragraph(file, "Put the box away.").props).toBe(paragraph(file, "Done.").props);
  });

  it("is plain words where the letter belongs to a word, as 2D prints", async () => {
    const file = await listed();
    await typedAfter(file, STEPS[1] ?? "", ["2D prints lie on the table."]);
    expect(paragraph(file, "2D prints").text).toBe("2D prints lie on the table.");
    expect(paragraph(file, "2D prints").props).not.toContain("w:ind");
  });
});

describe("a save that changes the numbers of items", () => {
  const BUT = "Proven unchanged: every other block but for those numbers,";

  it("names them where a new item goes before them", async () => {
    const file = await listed();
    const text = await typedAfter(file, STEPS[1] ?? "", [`- ${NEW}`]);
    expect(text).toContain(
      "this save changed the numbers of items: body.md lines 5-6, ⟨3.⟩ to ⟨4.⟩, are now ⟨4.⟩ to ⟨5.⟩.",
    );
    expect(text).toContain(BUT);
  });

  for (const flags of [[], ["--track"]])
    it(`names the one that is left after an item taken out${flags.length > 0 ? ", tracked" : ""}`, async () => {
      const file = await listed();
      editBody(file, (ls) => ls.filter((l) => !l.endsWith(STEPS[2] ?? "")));
      const text = await save(file, ...flags);
      expect(text).toMatch(/changed the numbers of items: body\.md line \d, ⟨4\.⟩, is now ⟨3\.⟩\./u);
      expect(text).toContain(BUT);
    });

  it("says nothing of numbers where a new item ends the list", async () => {
    const file = await listed();
    const text = await typedAfter(file, STEPS[3] ?? "", [`- ${NEW}`]);
    expect(text).not.toContain("changed the numbers");
    expect(text).toContain("Proven unchanged: every other block,");
  });
});
