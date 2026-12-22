// What a save that puts an item in or takes one out leaves untrue in the words that name items by number or count
// them: "clause 3" where the clause is 4 now or gone, "these four rules" where there are five. Named with what to
// write; a reference to another document, a number of other things and one the save wrote anew are none.
import { afterEach, describe, expect, it } from "vitest";
import { inserted, removeCopies } from "./testing/files.ts";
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
    const file = clauses("The deed asks this too (Minutes of the yard board, 9 March 2026, item 3).", "Under the Lease, clause 3 binds the heirs. See the papers of 9.3.2026, item 3.");
    const typed: Edit = (lines) => lines.map((l) => l.replace("3. Fences", "4. Fences"));
    expect(await left(file, typed, inserted("The keeper sees to this: Repairs.", "# 3. Lamps", "", "Dry them."))).toEqual([]);
    const own = clauses("Otherwise, clause 3 holds.");
    expect(await left(own, typed, inserted("The keeper sees to this: Repairs.", "# 3. Lamps", "", "Dry them."))).toEqual([
      'body.md line 9 ("Otherwise, clause 3 holds."): "clause 3" names "Fences", which has another number now. Write "clause 4" there.',
    ]);
  });

  it("to a heading a save took out is named", async () => {
    const file = clauses("A keeper who lets this slip answers under clause 3.");
    expect(await left(file, without("Fences"))).toEqual([
      'body.md line 5 ("A keeper who lets this slip answers under clause 3."): "clause 3" names "Fences", which this work took out. Name what holds now, or take the words out.',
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

  it("is not named where its sentence counts two things, nor in the heading of what it counts", async () => {
    const rules = ["Ring the bell.", "Lock the gate.", "Dry the lamps."].map(rule).join("");
    const more = inserted("Lock the gate", "- Oil the hinge.");
    expect(await left(wordFile("Yard rules.docx", para("These three rules and three habits keep the yard.") + rules), more)).toEqual([]);
    expect(await left(wordFile("Yard rules.docx", head("Three bells, three lamps, and one locked gate") + rules), more)).toEqual([]);
    expect(await left(wordFile("Yard rules.docx", head("Three habits of a keeper") + rules), more)).toEqual([]);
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
