// Items typed in the text of a Word file: which list each goes into, and the number it has there.
import { expect, it } from "vitest";
import { para, partOf, run, table } from "../testing/word.ts";
import { file, itemOf, listed, p, saved, under, written } from "../testing/word-folder.ts";

const NUMBERED = 2;
const BULLETS = 1;
const both = file(p("Rake", itemOf(BULLETS)), p("Hoe", itemOf(BULLETS)), p("Between."), p("One", itemOf(NUMBERED)), p("Two", itemOf(NUMBERED)), p("Last."));
const plain = file(p("Words."));
/** The items among the lines, without the tag of a style that new ones may have. */
const items = (lines: readonly string[]): string[] => lines.filter((l) => l.includes("⟨")).map((l) => l.replaceAll(/\[List (?:Number|Bullet)\] /gu, ""));

const letters = listed(file(p("Rake", itemOf(7)), p("Hoe", itemOf(7)), p("Spade", itemOf(7)), p("End.")), { 7: [["upperLetter", "%1."], ["lowerLetter", "(%2)"]] });

it("an item typed among items, with a dash, with the number the folder shows or with one of another form, is one of their list, and those after it count on", async () => {
  for (const [what, typed] of [
    ["with a dash", ["- Fork"]],
    ["with the number that the folder shows", ["- ⟨C.⟩ Fork"]],
    ["with a number of another form", ["1. Fork"]],
  ] as const) {
    const s = await saved(letters, under("Hoe", ...typed));
    expect(items(s.lines), what).toEqual(["- ⟨A.⟩ Rake", "- ⟨B.⟩ Hoe", "- ⟨C.⟩ Fork", "- ⟨D.⟩ Spade"]);
    expect(s.notes, what).toContain("renumbered");
  }
});

it("an item typed in place of a list's last one, whose line is taken out, is of its style and in its list", async () => {
  const [bullets, quote] = [`${itemOf(BULLETS)}<w:contextualSpacing/>`, '<w:pStyle w:val="Quote"/>'];
  const from = file(p("Bring these.", quote), p("Rope", bullets), p("Rake", bullets), p("And go.", quote));
  const s = await saved(from, (all) => all.map((l) => (l.includes("Rake") ? "- A flask" : l)));
  expect(items(s.lines)).toEqual(["- ⟨•⟩ Rope", "- ⟨•⟩ A flask"]);
  expect(s.xml()).toBe(partOf(from).replace("Rake", "A flask"));
});

it("items two spaces in are of the list's next level, and the level above counts on past them", async () => {
  const s = await saved(letters, under("Hoe", "  - Tine", "  - Shaft"));
  expect(items(s.lines)).toEqual(["- ⟨A.⟩ Rake", "- ⟨B.⟩ Hoe", "  - ⟨(a)⟩ Tine", "  - ⟨(b)⟩ Shaft", "- ⟨C.⟩ Spade"]);
});

it("numbers typed after a list go on with it where they follow its last, and else start one of their own at the number typed", async () => {
  expect(items((await saved(both, under("Two", "3. Three", "4. Four"))).lines).slice(-2)).toEqual(["- ⟨3.⟩ Three", "- ⟨4.⟩ Four"]);
  expect(items((await saved(letters, under("Spade", "1. Anew", "2. Again"))).lines).slice(-3)).toEqual(["- ⟨C.⟩ Spade", "- ⟨1.⟩ Anew", "- ⟨2.⟩ Again"]);
  const s = await saved(both, under("Last.", "7. Seven", "8. Eight", "Words.", "1. Anew"));
  expect(items(s.lines).slice(-3)).toEqual(["- ⟨7.⟩ Seven", "- ⟨8.⟩ Eight", "- ⟨1.⟩ Anew"]);
});

it("numbers beside bullets, or one level in under one, are a list of their own from 1, and a dash beside numbers is their next", async () => {
  const s = await saved(both, (all) => under("Two", "- Three")(under("Rake", "  1. Tines", "  2. Shaft")(under("Hoe", "1. Fork", "2. Saw")(all))));
  expect(items(s.lines)).toEqual([
    ...["- ⟨•⟩ Rake", "  - ⟨1.⟩ Tines", "  - ⟨2.⟩ Shaft", "- ⟨•⟩ Hoe", "- ⟨1.⟩ Fork", "- ⟨2.⟩ Saw"],
    ...["- ⟨1.⟩ One", "- ⟨2.⟩ Two", "- ⟨3.⟩ Three"],
  ]);
});

it("bullets typed as numbers are one list from the number typed, and numbers typed as bullets are bullets", async () => {
  const s = await saved(both, written(["⟨•⟩ Rake", "⟨4.⟩ Rake"], ["- ⟨•⟩ Hoe", "5. Hoe"], ["⟨1.⟩ One", "⟨•⟩ One"], ["⟨2.⟩ Two", "⟨•⟩ Two"]));
  expect(items(s.lines)).toEqual(["- ⟨4.⟩ Rake", "- ⟨5.⟩ Hoe", "- ⟨•⟩ One", "- ⟨•⟩ Two"]);
});

it("a number left out of one item among others asks for no bullet, and is told", async () => {
  const s = await saved(both, written(["- ⟨2.⟩ Two", "- Two"]));
  expect(items(s.lines).slice(-1)).toEqual(["- ⟨2.⟩ Two"]);
  expect(s.notes).toEqual(["label_left_out"]);
});

it("a new list has the form of number it is typed with: 1., a), (i), A., or a word with its number", async () => {
  for (const [what, typed, numbers] of [
    ["1.", ["1. Oak", "2. Ash"], ["1.", "2."]],
    ["a)", ["- a) Oak", "- b) Ash"], ["a)", "b)"]],
    ["(i)", ["- (i) Oak", "- (ii) Ash"], ["(i)", "(ii)"]],
    ["A.", ["- A. Oak", "- B. Ash"], ["A.", "B."]],
    ["a word", ["- Step 1 Dig", "- Step 2 Plant"], ["Step 1", "Step 2"]],
  ] as const) {
    const { lines } = await saved(plain, under("Words.", ...typed));
    expect(items(lines).map((l) => /⟨(.*?)⟩/u.exec(l)?.[1]), what).toEqual(numbers);
  }
});

it("bullets and numbers of several levels stand in one another where they were typed", async () => {
  const s = await saved(plain, under("Words.", "1. Dig", "  - • Spade", "    - • Handle", "  - • Fork", "2. Plant", "Between.", "- Oak", "  1. Seed", "  2. Tree", "- Ash"));
  expect(items(s.lines)).toEqual([
    ...["- ⟨1.⟩ Dig", "  - ⟨o⟩ Spade", "    - ⟨▪⟩ Handle", "  - ⟨o⟩ Fork", "- ⟨2.⟩ Plant"],
    ...["- ⟨•⟩ Oak", "  - ⟨1.⟩ Seed", "  - ⟨2.⟩ Tree", "- ⟨•⟩ Ash"],
  ]);
});

it("a new bullet that begins with a day, a part of the text, a quarter or an initial keeps its words", async () => {
  for (const [what, words] of [
    ["a day", "On 4 May the hedge was cut."],
    ["a part of the text", "Section 4 covers the gate"],
    ["a quarter", "Q3 was wet"],
    ["an initial", "A. Smith spoke"],
  ] as const) {
    for (const [name, at] of [["both", "Hoe"], ["plain", "Words."]] as const) {
      const { lines } = await saved(name === "both" ? both : plain, under(at, `- ${words}`, "- Other words"));
      expect(lines, what).toContain(`- ⟨•⟩ ${words}`);
    }
  }
});

it("an item's words stay words, whatever letter or number they begin with", async () => {
  const s = await saved(both, written(["⟨1.⟩ One", "⟨1.⟩ E. coli"], ["⟨2.⟩ Two", "⟨2.⟩ 3. Two"]));
  expect(items(s.lines).slice(-2)).toEqual(["- ⟨1.⟩ E. coli", "- ⟨2.⟩ 3. Two"]);
});

it("a line, a heading and a quotation after a list that is all the text are none of its items", async () => {
  const s = await saved(file(p("One", itemOf(NUMBERED)), p("Two", itemOf(NUMBERED))), under("Two", "Plain words.", "# A head", "[Quote] Said."));
  expect(s.lines).toEqual(["- ⟨1.⟩ One", "- ⟨2.⟩ Two", "Plain words.", "# A head", "[Quote] Said."]);
});

it("of an item whose words are taken out over a table that ends the text the bullet goes too, and that is told", async () => {
  const s = await saved(file(table([["Oak", "12"]]), p("Rake", itemOf(BULLETS))), (all) => all.filter((l) => !l.includes("Rake")));
  expect(items(s.lines)).toEqual([]);
  expect(s.report).toMatchObject({ lines: [{ k: "deleted", text: "Rake", emptied: true, unlisted: true }] });
});

const terms = listed(
  file(p("Term", itemOf(7)), p("Fees", itemOf(7, 1)), p("Costs", itemOf(7, 1)), p("Law", itemOf(7)), p("Signed.")),
  { 7: [["decimal", "%1."], ["lowerLetter", "(%2)"], ["lowerRoman", "(%3)"]] },
);
it("a clause's own level begins again under a new clause, typed as the folder shows it or with dashes alone", async () => {
  for (const [what, typed] of [
    ["as the folder shows it", ["- ⟨3.⟩ Notice", "  - ⟨(a)⟩ By hand", "  - ⟨(b)⟩ By post"]],
    ["with dashes alone", ["- Notice", "  - By hand", "  - By post"]],
  ] as const) {
    const { lines } = await saved(terms, under("Law", ...typed));
    expect(items(lines).slice(-3), what).toEqual(["- ⟨3.⟩ Notice", "  - ⟨(a)⟩ By hand", "  - ⟨(b)⟩ By post"]);
  }
});

it("clause numbers typed in a text without a list make one list of their levels, whose numbers go on", async () => {
  const first = await saved(plain, under("Words.", "- C1 Works", "  - C1.1 Fees", "  - C1.2 Costs", "- C2 Law"));
  const s = await saved(first.file, under("Law", "  - C2.1 Notice"));
  expect(items(s.lines)).toEqual(["- ⟨C1⟩ Works", "  - ⟨C1.1⟩ Fees", "  - ⟨C1.2⟩ Costs", "- ⟨C2⟩ Law", "  - ⟨C2.1⟩ Notice"]);
});

const HEAD = '<w:pStyle w:val="Heading1"/>';
const headed = listed(file(p("Works", HEAD + itemOf(7)), p("Words."), p("Fees", HEAD + itemOf(7)), p("More.")), { 7: [["decimal", "B%1"], ["decimal", "B%1.%2"]] });
it("clause numbers under a heading that a list numbers are that list's next level, under a new heading too", async () => {
  const s = await saved(headed, (all) => under("More.", "# B3 Law", "- B3.1 Notice")(under("Words.", "- B1.1 First", "- B1.2 Second")(all)));
  expect(items(s.lines)).toEqual(["# ⟨B1⟩ Works", "  - ⟨B1.1⟩ First", "  - ⟨B1.2⟩ Second", "# ⟨B2⟩ Fees", "# ⟨B3⟩ Law", "  - ⟨B3.1⟩ Notice"]);
});

it("a clause typed with a number that does not follow is refused with the number that does", async () => {
  for (const [what, from, at, typed, right] of [
    ["a heading's clause", headed, "Words.", ["- B1.3 First"], "B1.1"],
    ["a new clause", plain, "Words.", ["- C1 First", "- C3 Third"], "C2"],
    ["the clause of a new heading", headed, "More.", ["# B3 Law", "- B3.2 Notice"], "B3.1"],
  ] as const) {
    const s = await saved(from, under(at, ...typed));
    expect(s.problems.map((x) => x.said).join(), what).toContain(`write ${right} here`);
    expect(s.file, what).toEqual(from);
  }
});

it("a heading typed with a number has it once where a list numbers the headings, and as words where none does", async () => {
  const s = await saved(headed, under("Words.", "# 1. Law", "# 2019 results"));
  expect(s.lines).toEqual(["# ⟨B1⟩ Works", "Words.", "# ⟨B2⟩ Law", "# ⟨B3⟩ 2019 results", "# ⟨B4⟩ Fees", "More."]);
  expect(s.notes).toEqual(["label_dropped", "renumbered"]);
  expect((await saved(plain, under("Words.", "[Heading 1] 1. Scope", "## 1.1 Fees"))).lines).toEqual(["Words.", "# 1. Scope", "## 1.1 Fees"]);
});

const STOPS = '<w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs><w:ind w:left="720" w:hanging="720"/>';
const typedNumber = (number: string, words: string): string => para(`${run(number)}<w:r><w:tab/></w:r>${run(words)}`, { props: STOPS });
const byHand = file(typedNumber("1.", "Rent"), typedNumber("2.", "Rates"), p("Words."));
it("a line typed with the next number under lines numbered by hand is numbered so, with their tab and indent, and one from 1 is a list", async () => {
  const s = await saved(byHand, under("Rates", "3. Fuel", "4. Law"));
  expect(s.lines.slice(0, 4)).toEqual(["1.⇥Rent", "2.⇥Rates", "3.⇥Fuel", "4.⇥Law"].map((l) => `[indent 36 pt · hanging 36 pt · tabs 36 pt] ${l}`));
  expect(items((await saved(byHand, under("Rates", "1. Fuel", "2. Law"))).lines)).toEqual(["- ⟨1.⟩ Fuel", "- ⟨2.⟩ Law"]);
});

it("a line numbered by hand between two items has the list's indent, and the items after it keep their numbers", async () => {
  const s = await saved(both, under("One", "- 1A. Half", "- 1B. More"));
  expect(s.lines.slice(-5, -1)).toEqual(["- ⟨1.⟩ One", "[indent 18 pt · hanging 18 pt] 1A.⇥Half", "[indent 18 pt · hanging 18 pt] 1B.⇥More", "- ⟨2.⟩ Two"]);
});

it("a list in a cell is one list from its own first number, and a number alone in a cell is words", async () => {
  const cells = file(p("One", itemOf(NUMBERED)), table([["Work", "Note"], ["Dig", "12"], ["Cut", ""]]), p("End."));
  const s = await saved(cells, written(["| 12 |", "| 1. Spade ¶ 2. Fork ¶ 3. Rake |"], ["| Cut |", "| 2. Cut |"], [/\| *\|$/u, "| - Oak ¶ - Ash |"]));
  expect(items(s.lines).slice(1)).toEqual(["| Dig | - ⟨1.⟩ Spade ¶ - ⟨2.⟩ Fork ¶ - ⟨3.⟩ Rake |", "| 2. Cut | - ⟨•⟩ Oak ¶ - ⟨•⟩ Ash |"]);
  const turned = await saved(s.file, written([/\[List Bullet\] - ⟨•⟩ Oak ¶ .* Ash/u, "1. Oak ¶ 2. Ash"]));
  expect(items(turned.lines).at(-1)).toBe("| 2. Cut | - ⟨1.⟩ Oak ¶ - ⟨2.⟩ Ash |");
  const rows = await saved(cells, under("| Cut", "| - Oak | 1. Seed ¶ 2. Tree |", "| - Ash | 3. Post ¶ 4. Rail |"));
  expect(items(rows.lines).slice(1)).toEqual(["| - ⟨•⟩ Oak | - ⟨1.⟩ Seed ¶ - ⟨2.⟩ Tree |", "| - ⟨•⟩ Ash | - ⟨3.⟩ Post ¶ - ⟨4.⟩ Rail |"]);
});
