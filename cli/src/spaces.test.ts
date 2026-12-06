// Looks on spaces: a run of only spaces shows its colour, highlight or strike, a span's look taken off goes from the
// spaces beside it too, and a space typed beside a coloured word takes the look of the text it is written in.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, removeCopies } from "./testing/files.ts";
import { mainXml, wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const run = (text: string, props = ""): string =>
  `<w:r>${props === "" ? "" : `<w:rPr>${props}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const RED = '<w:color w:val="FF0000"/>';
const para = (...runs: string[]): string => `<w:p>${runs.join("")}</w:p>`;
const lineWith = (file: string, words: string): string =>
  bodyLines(file).find((l) => l.includes(words)) ?? "";
const swap = (file: string, from: string | RegExp, to: string): void =>
  editBody(file, (lines) => lines.map((l) => l.replace(from, to)));
/** The words of the runs in red of the paragraph that holds `words`. */
const redWords = (file: string, words: string): string =>
  (
    mainXml(file)
      .split("</w:p>")
      .find((p) => p.includes(words)) ?? ""
  )
    .split("</w:r>")
    .filter((r) => r.includes(RED))
    .map((r) => /<w:t[^>]*>([^<]*)<\/w:t>/u.exec(r)?.[1] ?? "")
    .join("|");

describe("looks on spaces", () => {
  it("a space alone that carries a colour, a highlight or a strike shows its mark", async () => {
    const file = wordFile(
      "Rule.docx",
      para(run("If you begin"), run(" ", RED), run("construction of a source.")) +
        para(run("Text in"), run(" ", "<w:strike/>"), run("the second line.")) +
        para(run("A form's"), run(" ", '<w:highlight w:val="yellow"/>'), run("blank.")),
    );
    await runAo(["open", file], {});
    expect(lineWith(file, "construction")).toContain("begin[ ]{colour FF0000}construction");
    expect(lineWith(file, "second line")).toContain("in<s> </s>the");
    expect(lineWith(file, "blank")).toContain("form's[ ]{highlight yellow}blank");
  });

  it("a span's look taken off is taken off the spaces touching it too", async () => {
    const file = wordFile(
      "Rule.docx",
      para(
        run("If you begin "),
        run("actual", RED),
        run(" ", RED),
        run("construction of a source."),
      ),
    );
    await runAo(["open", file], {});
    swap(file, /\[actual ?\]\{colour FF0000\} ?/u, "actual ");
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(redWords(file, "construction")).toBe("");
  });

  it("a space typed beside a coloured word takes the look of the text it is written in", async () => {
    const file = wordFile(
      "Rule.docx",
      para(run("If you begin "), run("actual", RED), run("construction of a source.")),
    );
    await runAo(["open", file], {});
    swap(file, "[actual]{colour FF0000}construction", "[actual]{colour FF0000} construction");
    const saved = await runAo(["save", file], {});
    expect(saved.exit).toBe(0);
    expect(redWords(file, "construction")).toBe("actual");
  });
});
