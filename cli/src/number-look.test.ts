// A clause's number is drawn by its paragraph's mark. A look put on a whole line or taken off it goes to its number
// too, and a number that stands in another size than its words says so in the line's [ ], where it can be taken off.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bodyLines, editBody, inserted, removeCopies } from "./testing/files.ts";
import { bare } from "./testing/loan-terms.ts";
import { wordMadeFile } from "./testing/word-notes.ts";
import { mainXml } from "./testing/word.ts";

afterEach(removeCopies);

const size = (pt: number | null): string => (pt === null ? "" : `<w:sz w:val="${pt * 2}"/>`);
/** A line of list 4 whose mark states `mark` points and whose words `own`, each null for none. */
const item = (words: string, mark: number | null, own: number | null, lvl = 0): string =>
  `<w:p><w:pPr><w:numPr><w:ilvl w:val="${lvl}"/><w:numId w:val="4"/></w:numPr><w:rPr>${size(mark)}</w:rPr></w:pPr><w:r><w:rPr>${size(own)}</w:rPr><w:t>${words}</w:t></w:r></w:p>`;
const level = (k: number, fmt: string, text: string, look = ""): string =>
  `<w:lvl w:ilvl="${k}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="567" w:hanging="567"/></w:pPr>${look}</w:lvl>`;
const numbering = {
  abstracts: `<w:abstractNum w:abstractNumId="4"><w:multiLevelType w:val="multilevel"/>${level(0, "decimal", "%1.")}${level(1, "decimal", "%1.%2", `<w:rPr>${size(9)}</w:rPr>`)}${level(2, "bullet", "•")}</w:abstractNum>`,
  nums: '<w:num w:numId="4"><w:abstractNumId w:val="4"/></w:num>',
};
const terms = (...items: readonly string[]): string =>
  wordMadeFile("Pool terms.docx", items.join(""), { numbering });

/** The paragraph that holds these words; `now`: without what a tracked change records. */
function paraOf(file: string, words: string, now = true): string {
  const all = [...mainXml(file).matchAll(/<w:p[ >](?:(?!<\/w:p>)[\s\S])*<\/w:p>/gu)].map((m) => m[0]);
  const found = all.find((x) => x.includes(words)) ?? "";
  return now ? found.replace(/<w:rPrChange[\s\S]*?<\/w:rPrChange>/gu, "") : found;
}
const markOf = (p: string): string => /<w:pPr>[\s\S]*<\/w:pPr>/u.exec(p)?.[0] ?? "";

/** The body with `was` in one of its lines written `now`. */
const retyped =
  (was: string, now: string) =>
  (lines: string[]): string[] => {
    if (!lines.some((l) => l.includes(was))) throw new Error(`no line has ${was}: ${lines.join(" / ")}`);
    return lines.map((l) => l.replace(was, now));
  };

async function saved(file: string, edit: (lines: string[]) => string[], ...how: string[]): Promise<string> {
  await runAo(["open", file, ...how], {});
  editBody(file, edit);
  const said = await runAo(["save", file], {});
  expect(said.exit, said.text).toBe(0);
  return said.text;
}

describe("a look taken off a numbered line", () => {
  for (const track of [[], ["--track"]])
    it(`goes from its number too${track.length > 0 ? ", tracked" : ""}`, async () => {
      const file = terms(item("The pool opens at seven.", 14, 14), item("Shoes stay outside.", null, null));
      await saved(file, retyped("[Calibri 14 pt] - ⟨1.⟩ The pool", "- ⟨1.⟩ The pool"), ...track);
      expect(paraOf(file, "The pool opens at seven.")).not.toContain("<w:sz ");
      expect(bare(bodyLines(file))).toContain("- ⟨1.⟩ The pool opens at seven.");
      if (track.length > 0)
        expect(markOf(paraOf(file, "The pool opens at seven.", false))).toMatch(
          /<w:rPrChange [^>]*><w:rPr><w:sz w:val="28"\/><\/w:rPr><\/w:rPrChange>/u,
        );
    });

  it("is told once, on the line of its words", async () => {
    const file = terms(item("The pool opens at seven.", 14, 14));
    const said = await saved(file, retyped("[Calibri 14 pt] ", ""));
    expect(said.match(/^- body\.md line/gmu)).toHaveLength(1);
  });
});

describe("a look given to a whole numbered line", () => {
  it("is its number's too", async () => {
    const file = terms(item("The pool opens at seven.", null, null));
    await saved(file, retyped("- ⟨1.⟩", "[colour C00000] - ⟨1.⟩"));
    expect(markOf(paraOf(file, "The pool opens at seven."))).toContain('<w:color w:val="C00000"/>');
  });
});

describe("a number in another size than its words", () => {
  it("says so on its line, and goes with the word", async () => {
    const file = terms(item("The pool opens at seven.", 14, null), item("Shoes stay outside.", 14, 10));
    await runAo(["open", file], {});
    expect(bare(bodyLines(file)).slice(0, 2)).toEqual([
      "[number 14 pt] - ⟨1.⟩ The pool opens at seven.",
      "[Calibri 10 pt · number 14 pt] - ⟨2.⟩ Shoes stay outside.",
    ]);
    const said = await saved(file, (lines) =>
      retyped("[number 14 pt] ", "")(retyped(" · number 14 pt]", "]")(lines)),
    );
    expect(said).toContain("its number made its style's size");
    expect(said).toContain("its number made 10 pt");
    expect(paraOf(file, "The pool opens at seven.")).not.toContain("<w:sz ");
    expect(markOf(paraOf(file, "Shoes stay outside."))).toContain('<w:sz w:val="20"/>');
    expect(bare(bodyLines(file)).slice(0, 2)).toEqual([
      "- ⟨1.⟩ The pool opens at seven.",
      "[Calibri 10 pt] - ⟨2.⟩ Shoes stay outside.",
    ]);
  });

  it("is not said where the list sets the size, nor of a bullet", async () => {
    const file = terms(item("Rules", null, null), item("Shoes stay outside.", 14, null, 1), item("Boots too.", 14, null, 2));
    await runAo(["open", file], {});
    expect(bodyLines(file).join("\n")).not.toContain("number 14 pt");
  });

  it("is a new line's too where it is typed as the old one stands, and its words are the old one's", async () => {
    const file = terms(item("The pool opens at seven.", 14, null), item("Shoes stay outside.", 14, null));
    await saved(
      file,
      inserted("Shoes stay outside.", "[number 14 pt] - No running.", "- No diving."),
    );
    for (const words of ["No running.", "No diving."]) {
      expect(markOf(paraOf(file, words))).toContain('<w:sz w:val="28"/>');
      expect(paraOf(file, words).split("</w:pPr>")[1]).not.toContain("<w:sz ");
    }
  });
});
