// What a save that puts an item in or takes one out leaves untrue in the words that name items by number or count
// them: "clause 3" where the clause is 4 now or gone, "these four rules" where there are five. Named with what to
// write; a reference to another document, a number of other things and one the save wrote anew are none.
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { inserted, removeCopies } from "./testing/files.ts";
import { begin, fld } from "./testing/toc.ts";
import { left, para, table, type Edit } from "./testing/untrue.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const head = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const rule = (text: string): string =>
  `<w:p><w:pPr><w:pStyle w:val="ListNumber"/></w:pPr><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const without = (text: string): Edit => (lines) => lines.filter((l) => !l.includes(text));


describe("a typed reference", () => {
  const clauses = (...tail: readonly string[]): string =>
    wordFile(
      "Yard letting.docx",
      [
        ...["1. Rent", "2. Repairs", "3. Fences"].flatMap((h) => [head(h), para(`The keeper sees to this: ${h.slice(3)}.`)]),
        ...tail.map(para),
      ].join(""),
    );

  it("to a heading that stands under another number now is named with the new one", async () => {
    const file = clauses("A keeper who lets this slip answers under clause 3.", "Section 3 of the Quarries Act 1954 holds too.");
    const typed: Edit = (lines) => lines.map((l) => l.replace("3. Fences", "4. Fences"));
    expect(await left(file, typed, inserted("The keeper sees to this: Repairs.", "# 3. Lamps", "", "Dry them."))).toEqual([
      'body.md line 9 ("A keeper who lets this slip answers under clause 3."): "clause 3" names "Fences", which has another number now. Write "clause 4" there.',
    ]);
  });

  it("to items Word counts is named with the others an item put in moved, and a count of them too", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [
        para("These four rules bind every keeper."),
        ...["Ring the bell.", "Lock the gate (see rule 4).", "Dry the lamps.", "Sweep the shed."].map(rule),
        para("Rules 1 to 3 hold in winter. Rule 1 holds in summer. Article 4 of the Quarries Act holds all year."),
      ].join(""),
    );
    expect(await left(file, inserted("Lock the gate", "- Oil the hinge."))).toEqual([
      'Typed references in body.md line 3 ("Lock the gate (see rule 4).") and body.md line 7 ("Rules 1 to 3 hold in winter. Rule 1…"): the numbers they name stand for other items now. Write "rule 5" and "Rules 1 to 4" there, in that order.',
      'body.md line 1 ("These four rules bind every keeper."): it counts 4, and there are 5 since this work. Make it agree, unless it counts something else.',
    ]);
  });

  it("the save wrote for the new numbers is not named", async () => {
    const file = clauses("A keeper who lets this slip answers under clause 3.");
    const typed: Edit = (lines) =>
      lines.map((l) => l.replace("3. Fences", "4. Fences").replace("under clause 3", "under clause 4"));
    expect(await left(file, typed, inserted("The keeper sees to this: Repairs.", "# 3. Lamps", "", "Dry them."))).toEqual([]);
  });

  it("to an item of another paper, named before it or by its day, is not named", async () => {
    const file = clauses("The deed asks this too (Minutes of the yard board, 9 March 2026, item 3).", "Under the Lease, clause 3 binds the heirs. See the papers of 9.3.2026, item 3.", "Regulation 2021/77/EU Article 3 holds, and QRA Article 3.", "Slips are dealt with in the Law of Quays § 3 cmt. c, 2010.", "Ott, On slips, Quay Studies, vol. 5, article 3, 2016. Rask, On piers, Quay Studies 41(2), article 3.");
    const typed: Edit = (lines) => lines.map((l) => l.replace("3. Fences", "4. Fences"));
    expect(await left(file, typed, inserted("The keeper sees to this: Repairs.", "# 3. Lamps", "", "Dry them."))).toEqual([]);
    const own = clauses("Otherwise, clause 3 holds.", "Under § 3 the heirs pay too.");
    expect(await left(own, typed, inserted("The keeper sees to this: Repairs.", "# 3. Lamps", "", "Dry them."))).toEqual([
      'Typed references in body.md line 9 ("Otherwise, clause 3 holds.") and body.md line 10 ("Under § 3 the heirs pay too."): the numbers they name stand for other items now. Write "clause 4" and "§ 4" there, in that order.',
    ]);
  });

  it("is named where the item that moved up to its number happens to have the sentence's words", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [
        ...["Ring the bell.", "Lock the gate.", "Dry the lamps.", "Sweep the shed.", "Oil the hinge."].map(rule),
        para("In winter rules 3 and 4 hold for the shed too."),
        para("Who keeps the shed follows rule 3 first."),
      ].join(""),
    );
    expect(await left(file, without("Lock the gate"))).toEqual([
      'Typed references in body.md line 5 ("In winter rules 3 and 4 hold for the shed too.") and body.md line 6 ("Who keeps the shed follows rule 3 first."): the numbers they name stand for other items now. Write "rules 2 and 3" and "rule 2" there, in that order.',
    ]);
  });

  it("in two paragraphs that read alike is told once by a check, with how many they are and the number to write once", async () => {
    const yard = (...all: readonly string[]): string =>
      wordFile("Yard.docx", [...all.map(rule), para("Whoever lets the lamps on the long pier go out answers for the harm as is said in rule 3."), para("Whoever leaves the old shed open overnight answers for the harm as is said in rule 3.")].join(""));
    const old = yard("Ring the bell.", "Lock the gate.", "Dry the lamps.");
    const { text } = await runAo(["check", yard("Ring the bell.", "Oil the hinge.", "Lock the gate.", "Dry the lamps."), "--against", old], { PATH: "" });
    expect(text.split("\n").filter((l) => l.startsWith("- "))).toEqual([
      '- the text ("…for the harm as is said in rule 3."), 2 alike: "rule 3" names "Dry the lamps.", which has another number now. Write "rule 4" there.',
    ]);
  });

  it("to a heading a save took out is named", async () => {
    const file = clauses("A keeper who lets this slip answers under clause 3.");
    expect(await left(file, without("Fences"))).toEqual([
      'body.md line 5 ("A keeper who lets this slip answers under clause 3."): "clause 3" names "Fences", which this work took out. Name what holds now, or take the words out.',
    ]);
  });
});

describe("a caption named in words", () => {
  const field = (code: string, shown: string): string =>
    `${begin(` ${code} `)}<w:r><w:t>${shown}</w:t></w:r>${fld("end")}`;
  const caption = (words: string, number: string): string =>
    `<w:p><w:pPr><w:pStyle w:val="Caption"/></w:pPr><w:r><w:t xml:space="preserve">Figure </w:t></w:r>${number}<w:r><w:t xml:space="preserve">: ${words}</w:t></w:r></w:p>`;
  const counted = (k: number): string => field("SEQ Figure \\* ARABIC", String(k));
  const yard = (...tail: readonly string[]): string =>
    wordFile("Yard.docx", [...["The gate", "The slip", "The shed"].map((w, k) => caption(w, counted(k + 1))), ...tail.map(para)].join(""));
  const more = inserted("The gate", "[Caption] Figure 2: The pier");

  it("is named with its new number where a caption put in before it counts it on", async () => {
    const file = yard("The slip in Figure 2 is steep, and figure 1 is old.", "Figures 2 and 3 were taken in May.", "Figure 2 of the old report shows the pier.", "Under the Lease, Figure 3 is another.");
    expect(await left(file, more)).toEqual([
      'Typed references in body.md line 5 ("The slip in Figure 2 is steep, and figure 1 is old.") and body.md line 6 ("Figures 2 and 3 were taken in May."): the numbers they name stand for other items now. Write "Figure 3" and "Figures 3 and 4" there, in that order.',
    ]);
    expect(await left(yard("See figure 3."), more)).toEqual([
      'body.md line 5 ("See figure 3."): "figure 3" names "The shed", which has another number now. Write "figure 4" there.',
    ]);
  });

  it("is named where the caption is gone", async () => {
    expect(await left(yard("The path in Figure 2 is steep."), without(": The slip"))).toEqual([
      'body.md line 3 ("The path in Figure 2 is steep."): "Figure 2" names "The slip", which this work took out. Name what holds now, or take the words out.',
    ]);
  });
});

describe("a number that counts a list or a table", () => {
  it("is named where a row more makes it another", async () => {
    const file = wordFile(
      "Yard sites.docx",
      [
        para("All three sites open at eight. Three keepers share them."),
        table("Site | Gate", "North | Oak", "South | Ash", "East | Elm"),
      ].join(""),
    );
    expect(await left(file, inserted("| Elm |", "| West | Fir |"))).toEqual([
      'body.md line 1 ("All three sites open at eight. Three keepers share them."): it counts 3, and there are 4 since this work. Make it agree, unless it counts something else.',
    ]);
  });

  it("is named where it says both of two rows that are three now, and not where it names the two itself", async () => {
    const file = (...lines: readonly string[]): string => wordFile("Yard sites.docx", [...lines.map(para), table("Site | Gate", "North | Oak", "South | Ash")].join(""));
    const more = inserted("| Ash |", "| West | Fir |");
    expect(await left(file("Both sites have a keeper.", "Ask at both of the sites."), more)).toEqual([
      'body.md line 1 ("Both sites have a keeper."): it counts 2, and there are 3 since this work. Make it agree, unless it counts something else.',
      'body.md line 2 ("Ask at both of the sites."): it counts 2, and there are 3 since this work. Make it agree, unless it counts something else.',
    ]);
    expect(await left(file("Both sites and sheds are dry.", "North and South: both keep a dog.", "Both keepers share a boat."), more)).toEqual([]);
  });

  it("is not named where its sentence counts two things, nor in the heading of what it counts", async () => {
    const rules = ["Ring the bell.", "Lock the gate.", "Dry the lamps."].map(rule).join("");
    const more = inserted("Lock the gate", "- Oil the hinge.");
    expect(await left(wordFile("Yard rules.docx", para("These three rules and three habits keep the yard.") + rules), more)).toEqual([]);
    expect(await left(wordFile("Yard rules.docx", head("Three bells, three lamps, and one locked gate") + rules), more)).toEqual([]);
    expect(await left(wordFile("Yard rules.docx", head("Three habits of a keeper") + rules), more)).toEqual([]);
  });

  it("is not named where the line that leads to a list counts people or months, and is where it counts what stands there", async () => {
    const [things, more] = [["Oars.", "A rope.", "A lamp."].map(rule).join(""), inserted("A rope", "- A map.")];
    for (const lead of ["The three parties agree as follows:", "For the three summer months we propose the following:", "For three people you need:", "Three members have asked for:"]) expect(await left(wordFile("Trip.docx", para(lead) + things), more)).toEqual([]);
    for (const lead of ["Bring the following three pieces of gear:", "The trip is made in three steps, as follows:", "We carry three pieces:", "Three pieces of gear have to go along:"])
      expect(await left(wordFile("Trip.docx", para(lead) + things), more)).toHaveLength(1);
  });

  it("is not named where it counts another thing or nothing changed", async () => {
    const file = wordFile(
      "Yard sites.docx",
      [
        para("The three keepers share the sites. Come within three days."),
        table("Site | Gate", "North | Oak", "South | Ash", "East | Elm"),
      ].join(""),
    );
    expect(await left(file, inserted("| Elm |", "| West | Fir |"))).toEqual([]);
  });
});
