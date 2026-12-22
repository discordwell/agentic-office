// How a section starts, changed on the break line that stands before it: next page, continuous, even page or odd page,
// as Word's Layout > Page Setup > Section start.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const p = (text: string): string => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const PAGE =
  '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const ends = (text: string, type = ""): string =>
  `<w:p><w:pPr><w:sectPr>${type}${PAGE}</w:sectPr></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;

/** Each section's start as the file writes it, without what a pending change records; "" where it names none. */
const starts = (file: string): readonly string[] =>
  (
    mainXml(file)
      .replace(/<w:sectPrChange.*?<\/w:sectPrChange>/gu, "")
      .match(/<w:sectPr>.*?<\/w:sectPr>/gu) ?? []
  ).map((s) => /<w:type w:val="(\w+)"\/>/u.exec(s)?.[1] ?? "");

/** Three sections: the hall, the garden and the yard, each after the first on a new page. */
async function opened(body = p("The hall opens at nine.") + ends("It closes at six.") + ends("The garden opens at ten.") + p("The yard is shut.")): Promise<string> {
  const file = wordFile("Rules.docx", body);
  expect((await runAo(["open", file], {})).exit).toBe(0);
  return file;
}
/** The body with its `n`-th break line's words after the dot written as `to`. */
const breakSays = (file: string, n: number, to: string): void => {
  let k = 0;
  editBody(file, (lines) => lines.map((l) => (l.includes("⟦section break") && ++k === n ? l.replace(/· [a-z ]+⟧/u, `· ${to}⟧`) : l)));
};
const breaks = (file: string): readonly string[] => bodyLines(file).flatMap((l) => /⟦section break · ([^⟧]*)⟧/u.exec(l)?.[1] ?? []);

describe.each([
  ["direct", []],
  ["tracked", ["--track"]],
] as const)("the words of a section break's line, %s,", (_, args) => {
  it.each([
    ["continuous", "continuous", "the lines after it start on the same page"],
    ["odd page", "oddPage", "the lines after it start on the next odd page"],
    ["even page", "evenPage", "the lines after it start on the next even page"],
  ])("say how the next section starts: %s", async (word, value, said) => {
    const file = await opened();
    breakSays(file, 1, word);
    const out = await runAo(["save", file, ...args], {});
    expect(out.exit, out.text).toBe(0);
    expect(out.text).toContain(said);
    expect(starts(file)).toEqual(["", value, ""]);
    expect(breaks(file)).toEqual([word, "next page"]);
  });

  it("change with the page setup of the section that starts there, in one save", async () => {
    const file = await opened();
    breakSays(file, 1, "continuous");
    let k = 0;
    editBody(file, (lines) => lines.map((l) => (l.includes("⟦section break") && ++k === 2 ? l.replace("margins 72 pt", "margins 60 pt") : l)));
    const out = await runAo(["save", file, ...args], {});
    expect(out.exit, out.text).toBe(0);
    expect(starts(file)).toEqual(["", "continuous", ""]);
    expect(breaks(file)).toEqual(["continuous", "next page"]);
    expect(bodyLines(file).filter((l) => l.includes("margins 60 pt") && l.includes("⟦section break"))).toHaveLength(1);
  });

  it("change before the last section, with its page setup too", async () => {
    const file = await opened();
    breakSays(file, 2, "continuous");
    editBody(file, (lines) => lines.map((l) => (l.includes("⟦end of") ? l.replace("margins 72 pt", "margins 60 pt") : l)));
    const out = await runAo(["save", file, ...args], {});
    expect(out.exit, out.text).toBe(0);
    expect(starts(file)).toEqual(["", "", "continuous"]);
    expect(bodyLines(file).find((l) => l.includes("⟦end of"))).toContain("margins 60 pt");
  });
});

describe("a section break's line", () => {
  it("written back to next page takes the start off", async () => {
    const file = await opened(
      ends("The hall opens at nine.") + ends("The garden opens at ten.", '<w:type w:val="continuous"/>') + p("The yard is shut."),
    );
    expect(breaks(file)).toEqual(["continuous", "next page"]);
    breakSays(file, 1, "next page");
    expect((await runAo(["save", file], {})).exit).toBe(0);
    expect(starts(file)).toEqual(["", "", ""]);
    expect(breaks(file)).toEqual(["next page", "next page"]);
  });

  it("is refused where the save also puts a break into the section after it", async () => {
    const file = await opened(ends("The hall opens at nine.") + p("The garden opens at ten.") + p("The yard is shut."));
    breakSays(file, 1, "continuous");
    editBody(file, (lines) => lines.flatMap((l) => (l.includes("The garden") ? [l, "", "⟦section break · next page⟧"] : [l])));
    const out = await runAo(["save", file], {});
    expect(out.exit).toBe(1);
    expect(out.text).toContain("keep this line as it was, save, then write how the section after it starts");
    expect(breaks(file).filter((x) => x === "continuous")).toHaveLength(1);
  });

  it("with another word is refused with the four it takes", async () => {
    const file = await opened();
    breakSays(file, 1, "same page");
    const out = await runAo(["save", file], {});
    expect(out.exit).toBe(1);
    expect(out.text).toContain("next page, continuous, even page or odd page");
    expect(starts(file)).toEqual(["", "", ""]);
  });
});
