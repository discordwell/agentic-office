// What stands in a table's cell of a Word file: its paragraphs as a line shows them, their looks, and words typed in it.
import { expect, it } from "vitest";
import { HEADING } from "../testing/word.ts";
import { cell, file, grid, itemOf, p, saved, under, written } from "../testing/word-folder.ts";

const GEORGIA = '<w:rFonts w:ascii="Georgia" w:hAnsi="Georgia"/><w:sz w:val="18"/>';
const GREY = '<w:color w:val="808080"/>';
const several = (...paras: readonly string[]): string => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${paras.join("")}</w:tc>`;
const form = file(
  p("Words."),
  grid(
    "",
    cell("Oak", { look: GEORGIA }) + cell("", { props: `<w:rPr>${GEORGIA}</w:rPr>` }),
    several(p("First."), p("Second.", '<w:ind w:left="720"/>')) + cell("Head", { props: HEADING }),
    cell("Ash", { look: GEORGIA }) + cell("name here", { look: GREY + GEORGIA }),
  ),
  p("End."),
);
const rows = (all: readonly string[]): string[] => all.filter((l) => l.startsWith("|"));

it("a cell's paragraphs stand in its row with a ¶ between, each with its own style and look", async () => {
  expect(rows((await saved(form, (all) => all)).lines)).toEqual(["| [Oak]{Georgia 9 pt} |  |", "| First. ¶ [indent 36 pt] Second. | # Head |", "| [Ash]{Georgia 9 pt} | [name here]{Georgia 9 pt · colour 808080} |"]);
});

it("the paragraphs of a cell are typed anew, taken out and added with ¶, each with its own look, as items and headings too, and a number that stands alone is words", async () => {
  for (const [what, was, now, reads] of [
    ["words of the first typed anew leave the second its look", "First.", "Quite other", "Quite other ¶ [indent 36 pt] Second."],
    ["the last taken out leaves the first as it was", / ¶ .*?Second\./u, "", "First."],
    ["new ones look as the one before them but for what they ask", "Second.", "Second. ¶ Third. ¶ [centered] Fourth.", "First. ¶ [indent 36 pt] Second. ¶ [indent 36 pt] Third. ¶ [indent 36 pt · centered] Fourth."],
    ["a heading and items are what they are on a line", "First.", "First. ¶ ## Sub ¶ - Spade ¶ 1. Dig ¶ 2. Cut", "First. ¶ ## Sub ¶ - ⟨•⟩ Spade ¶ - ⟨1.⟩ Dig ¶ - ⟨2.⟩ Cut ¶ [indent 36 pt] Second."],
    ["a number that stands alone is words and no list", "First.", "2. Deliveries", "2. Deliveries ¶ [indent 36 pt] Second."],
  ] as const) {
    const s = await saved(form, written([was, now]));
    expect(rows(s.lines)[1]?.replaceAll("[List Bullet] ", "").replaceAll("[List Number] ", ""), what).toBe(`| ${reads} | # Head |`);
  }
});

it("words typed in an empty cell take the look its paragraph has, and never a prompt's grey", async () => {
  const s = await saved(form, written([/(Oak.*\| )/u, "$1Elm "]));
  expect(rows(s.lines)[0]).toBe("| [Oak]{Georgia 9 pt} | [Elm]{Georgia 9 pt} |");
  const bare = await saved(file(p("Words."), grid("", cell("Oak", { look: GEORGIA }) + cell(""), cell("Ash", { look: GEORGIA }) + cell("name here", { look: GREY + GEORGIA })), p("End.")), written(["|  |", "| Elm |"]));
  expect(bare.lines[1]).toContain("· Georgia 9 pt]");
  expect(rows(bare.lines)).toEqual(["| Oak | Elm |", "| Ash | [name here]{colour 808080} |"]);
  expect(bare.report).toMatchObject({ lines: [{ k: "text", made: expect.stringContaining("Georgia") as string }] });
});

it("the words of a cell's [ ] are the cell's fill and its paragraph's and words' looks, and go with the word", async () => {
  const s = await saved(form, written([/\[name here\]\{[^}]*\}/u, "[shaded D9E2F3 · centered · Arial 9 pt · bold] name here"]));
  expect(rows(s.lines)[2]).toBe("| [Ash]{Georgia 9 pt} | [shaded D9E2F3 · centered] [**name here**]{Arial 9 pt} |");
  expect(s.xml()).toMatch(/<w:shd [^>]*w:fill="D9E2F3"/u);
  const off = await saved(s.file, written([/\[shaded D9E2F3 · centered\] /u, ""]));
  expect(rows(off.lines)[2]).toBe("| [Ash]{Georgia 9 pt} | [**name here**]{Arial 9 pt} |");
  expect(off.xml()).not.toContain("<w:shd");
});

it("a [ ] in a cell that is no look and no style of the file is refused, with the row that has it as words", async () => {
  const s = await saved(form, written(["First.", "[sparkling] First."]));
  expect(s.problems).toHaveLength(1);
  expect(s.problems[0]?.instead).toContain("\\[sparkling] First.");
  expect(rows((await saved(form, written([/^\{\w+\} \| First.*/u, s.problems[0]?.instead ?? ""]))).lines)[1]).toBe("| \\[sparkling] First. ¶ [indent 36 pt] Second. | # Head |");
});

it("a new row holds its cells' paragraphs, items and looks as they were typed", async () => {
  const s = await saved(form, under("Ash", "| [right-aligned] Yew ¶ [Low]{Arial 40 pt} | [shaded FFF2CC] - Dig ¶ - Cut |"));
  expect(rows(s.lines)[3]?.replaceAll("[List Bullet] ", "").replaceAll(/\{(?:Georgia 9 pt|colour auto)[^}]*\}/gu, "")).toMatch(/^\| \[right-aligned\] \[?Yew\]? ¶ (?:\[right-aligned\] )?\[Low\]\{Arial 40 pt\} \| \[shaded FFF2CC[^\]]*\] .*- ⟨•⟩ .*Dig.* ¶ .*- ⟨•⟩ .*Cut/u);
});

it("a row whose cells are written empty is emptied, with one space between its bars or two", async () => {
  for (const typed of ["| | |", "|  |  |"]) {
    const s = await saved(form, written([/\| \[Ash\].*/u, typed]));
    expect(rows(s.lines)[2]?.replace(/\[[^\]]*\]/gu, "")).toMatch(/^\| +\| +\|$/u);
  }
});

it("a new row in a table whose rows keep with the next keeps so in all its cells' paragraphs", async () => {
  const keep = "<w:keepNext/>";
  const from = file(p("Words."), grid("", cell("Oak", { props: keep }) + cell("1", { props: keep }), cell("Ash", { props: keep }) + cell("2", { props: keep })), p("End."));
  const s = await saved(from, written(["| 1 |", "| 1 ¶ More |"]));
  expect(s.xml().match(/<w:keepNext\/>/gu)).toHaveLength(5);
  const column = await saved(from, (all) => all.map((l) => (/\} \|/u.test(l) ? `${l} new |` : l)));
  expect(column.xml().match(/<w:keepNext\/>/gu)).toHaveLength(6);
});

it("a paragraph carried into a cell is the paragraph it was, with its list", async () => {
  const from = file(p("Rent", itemOf(2)), p("Rates", itemOf(2)), grid("", cell("Oak") + cell("Note")), p("End."));
  const s = await saved(from, ([rent = "", ...all]) => all.map((l) => l.replace("| Note |", `| Note ¶ ${rent} |`)));
  expect(s.lines.slice(0, 3)).toEqual([expect.stringContaining("Rates"), expect.stringContaining("⟦table"), "| Oak | Note ¶ - ⟨2.⟩ Rent |"]);
});

it("a look over several paragraphs of a cell, or over several lines, is on the words of each, and one over a row or after no words is refused", async () => {
  const from = file(grid("", cell("Work") + cell("Answer")), p("In short: here."), p("End."));
  const GREY = "{colour 808080}";
  /** Each paragraph's runs, a grey one's words in < >, a bold one's in * *. */
  const shown = (xml: string): string[] =>
    (xml.match(/<w:p>.*?<\/w:p>/gsu) ?? []).map((x) => (x.match(/<w:r>.*?<\/w:r>/gsu) ?? []).map((r) => ((t) => (r.includes('"808080"') ? `<${t}>` : t))(r.includes("<w:b/>") ? `*${r.replace(/<[^>]*>/gu, "")}*` : r.replace(/<[^>]*>/gu, ""))).join(""));
  const cases = [
    [`[One. ¶ Two. ¶ Three.]${GREY}`, ["<One.>", "<Two.>", "<Three.>"]],
    [`by [sea ¶ or air]${GREY} only`, ["by <sea>", "<or air> only"]],
    [`[one **two ¶ three** four]${GREY}`, ["<one ><*two*>", "<*three*>< four>"]],
    ["**oak ¶ ash** ¶ elm*", ["*oak*", "*ash*", "elm*"]],
  ] as const;
  for (const [typed, want] of cases) expect(shown((await saved(from, written(["Answer", typed]))).xml()).slice(1, 1 + want.length)).toEqual(want);
  const lines = await saved(from, (all) => all.flatMap((l) => (l.includes("In short") ? [l.replace("here.", "[One."), "Two.", `- Three.]${GREY}`] : [l])));
  expect(shown(lines.xml()).slice(2, 5)).toEqual(["In short: <One.>", "<Two.>", "<Three.>"]);
  for (const typed of [`oak or ash]${GREY}`, `[oak or ash${GREY}`, `oak or ash${GREY}`]) {
    const s = await saved(from, written(["Answer", typed]));
    expect([s.outcome, s.problems[0]?.said]).toEqual(["refused", expect.stringContaining(`${GREY} follows no [words]`)]);
  }
});
