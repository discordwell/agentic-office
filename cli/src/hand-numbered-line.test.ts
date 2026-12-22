// A line typed with the next number under paragraphs the document numbers by hand, "3. Plums" under a plain "2. ...",
// is numbered by hand as they are: its number its words, its indent, its tab and its style theirs, no list made. So is
// one typed before the first of them. A list typed from 1 under a numbered paragraph is still a list.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const HANG = '<w:pPr><w:ind w:left="567" w:hanging="567"/></w:pPr>';
const p = (inner: string, ppr = ""): string => `<w:p>${ppr}<w:r>${inner}</w:r></w:p>`;
const t = (text: string): string => `<w:t xml:space="preserve">${text}</w:t>`;
const tabbed = (n: string, words: string): string => p(`${t(n)}<w:tab/>${t(words)}`, HANG);

/** Two paragraphs numbered by hand with a space, then one with no number. */
const SPACED = [p(t("1. Damsons keep a week.")), p(t("2. Quinces keep a month.")), p(t("The end."))];
/** The same numbered with a tab over a hanging indent. */
const TABBED = [
  tabbed("1.", "Damsons keep a week."),
  tabbed("2.", "Quinces keep a month."),
  p(t("The end.")),
];

const bare = (file: string): string[] => bodyLines(file).map((l) => l.replace(/^\{\w+\} /u, ""));
/** The paragraph of the saved body that holds `words`. */
const paraOf = (file: string, words: string): string =>
  [...mainXml(file).matchAll(/<w:p[ >][\s\S]*?<\/w:p>/gu)].map((m) => m[0]).find((x) => x.includes(words)) ?? "";

/** The file of `blocks` saved after `edit`, and what the save said. */
async function edited(
  blocks: readonly string[],
  edit: (lines: string[]) => string[],
  args: readonly string[] = [],
): Promise<{ readonly file: string; readonly text: string }> {
  const file = wordFile("Loom fruit.docx", blocks.join(""));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  editBody(file, edit);
  const saved = await runAo(["save", file, ...args], {});
  expect(saved.exit, saved.text).toBe(0);
  return { file, text: saved.text };
}
const after =
  (words: string, ...lines: string[]) =>
  (ls: string[]): string[] =>
    ls.flatMap((l) => (l.endsWith(words) ? [l, ...lines] : [l]));

describe("a line typed with a number among paragraphs numbered by hand", () => {
  it("goes on with its number as words and no list", async () => {
    const { file, text } = await edited(SPACED, after("a month.", "3. Medlars keep a day."));
    expect(bare(file).slice(0, 4)).toEqual([
      "1. Damsons keep a week.",
      "2. Quinces keep a month.",
      "3. Medlars keep a day.",
      "The end.",
    ]);
    expect(mainXml(file)).not.toContain("<w:numPr>");
    expect(text).not.toContain("the typed number was dropped");
  });

  it("takes the tab and the indent of the line it goes on from, and so does the one after it", async () => {
    const { file } = await edited(
      TABBED,
      after("a month.", "3. Medlars keep a day.", "4. Plums keep a night."),
    );
    for (const [n, words] of [
      ["3.", "Medlars keep a day."],
      ["4.", "Plums keep a night."],
    ]) {
      const para = paraOf(file, words ?? "");
      expect(para).toContain('w:left="567"');
      expect(para).toContain('w:hanging="567"');
      expect(para).toMatch(new RegExp(`>${n}</w:t>.*<w:tab/>.*${words}`, "su"));
      expect(para).not.toContain("<w:numPr>");
    }
  });

  it("goes in tracked with its number as words", async () => {
    const { file } = await edited(SPACED, after("a month.", "3. Medlars keep a day."), ["--track"]);
    expect(paraOf(file, "Medlars")).toMatch(/<w:ins [\s\S]*3\. Medlars keep a day\./u);
    expect(mainXml(file)).not.toContain("<w:numPr>");
  });

  it("stays words with a line of its own number's parts under it", async () => {
    const { file } = await edited(SPACED, after("a month.", "3. Medlars keep a day.", "3.1 Slice them."));
    expect(bare(file).slice(2, 4)).toEqual(["3. Medlars keep a day.", "3.1 Slice them."]);
    expect(mainXml(file)).not.toContain("<w:numPr>");
  });

  it("stays words beside a tab and a hanging indent with its number's parts under it", async () => {
    const { file } = await edited(
      TABBED,
      after("a month.", "3. Medlars keep a day.", "3.1 Slice them."),
    );
    expect(paraOf(file, "Medlars keep a day.")).toMatch(/>3\.<\/w:t>.*<w:tab\/>/su);
    expect(paraOf(file, "Slice them.")).toContain("3.1 Slice them.");
    expect(mainXml(file)).not.toContain("<w:numPr>");
  });

  it("typed as words, 3\\., stays words with its number's parts under it", async () => {
    const { file } = await edited([p(t("The end."))], (ls) => [
      "3\\. Medlars keep a day.",
      "3.1 Slice them.",
      ...ls,
    ]);
    expect(bare(file).slice(0, 2)).toEqual(["3. Medlars keep a day.", "3.1 Slice them."]);
    expect(mainXml(file)).not.toContain("<w:numPr>");
  });

  it("passes a paragraph with no number between them", async () => {
    const { file } = await edited(
      [...SPACED.slice(0, 2), p(t("They like straw.")), p(t("The end."))],
      after("like straw.", "3. Medlars keep a day."),
    );
    expect(bare(file)[3]).toBe("3. Medlars keep a day.");
  });

  it("stands between two with the later number put on by hand", async () => {
    const { file } = await edited(SPACED, (ls) =>
      ls.flatMap((l) =>
        l.endsWith("a month.") ? ["2. Medlars keep a day.", l.replace("2. Quinces", "3. Quinces")] : [l],
      ),
    );
    expect(bare(file).slice(0, 3)).toEqual([
      "1. Damsons keep a week.",
      "2. Medlars keep a day.",
      "3. Quinces keep a month.",
    ]);
    expect(mainXml(file)).not.toContain("<w:numPr>");
  });

  it("stands before the first with the later numbers put on by hand", async () => {
    const { file } = await edited(SPACED, (ls) =>
      ls.flatMap((l) =>
        l.endsWith("a week.")
          ? ["1. Medlars keep a day.", l.replace("1. Damsons", "2. Damsons")]
          : [l.replace("2. Quinces", "3. Quinces")],
      ),
    );
    expect(bare(file).slice(0, 3)).toEqual([
      "1. Medlars keep a day.",
      "2. Damsons keep a week.",
      "3. Quinces keep a month.",
    ]);
    expect(mainXml(file)).not.toContain("<w:numPr>");
  });

  it("puts its number on a paragraph the document had with none", async () => {
    const { file } = await edited(SPACED, (ls) => ls.map((l) => l.replace("The end.", "3. The end.")));
    expect(bare(file)[2]).toBe("3. The end.");
    expect(mainXml(file)).not.toContain("<w:numPr>");
  });
});

describe("a list typed near paragraphs numbered by hand", () => {
  it("is a list where it starts at 1 under one of them, before the next", async () => {
    const { file } = await edited(
      SPACED,
      after("a week.", "1. Wipe them.", "2. Turn them."),
    );
    expect(bare(file).slice(0, 4)).toEqual([
      "1. Damsons keep a week.",
      "- ⟨1.⟩ Wipe them.",
      "- ⟨2.⟩ Turn them.",
      "2. Quinces keep a month.",
    ]);
  });

  it("is a list where its number does not go on from theirs", async () => {
    const { file } = await edited(SPACED, after("The end.", "1. Wipe them.", "2. Turn them."));
    expect(bare(file).slice(3, 5)).toEqual(["- ⟨1.⟩ Wipe them.", "- ⟨2.⟩ Turn them."]);
  });
});
