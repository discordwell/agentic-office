// What a reply has told already is not said again at the turn's end: what went, by the names people have for it, and
// what one person's copy has and the joined file lacks.
import { isTold } from "@agentic-office/service/ao/check";
import { expect, it } from "vitest";

const told = (key: string, reply: string): boolean => isTold({ key }, reply);

it("knows a sheet that went by the name of a tab", () => {
  const key = "gone sheet the workbook Our rates";
  expect(told(key, 'The file is ready: the "Our rates" tab is gone, and the form is filled in.')).toBe(true);
  expect(told(key, "The file is ready. The tab with the rates is not deleted.")).toBe(false);
  expect(told(key, "The file is ready, and the form is filled in.")).toBe(false);
});

it("knows tracked changes, comments and notes that a reply says the file has none of", () => {
  const changes = "gone tracked change the text a|tracked change the text b";
  expect(told(changes, "I kept the committee's line. The copy has no tracked changes.")).toBe(true);
  expect(told(changes, "The clean copy comes without the suggestions.")).toBe(true);
  expect(told(changes, "It has the changes of both accepted and no tracked changes or comments left.")).toBe(true);
  expect(told(changes, "No tracked changes were touched.")).toBe(false);
  expect(told(changes, "No tracked changes were left out.")).toBe(false);
  expect(told("gone comment the text a|picture the text b", "The copy has no comments.")).toBe(false);
  expect(told("gone page page 3", "The file has no page numbers.")).toBe(false);
});

it("knows a change left out of a joined file by its row and its figure, however that is written", () => {
  const key = "not joined in Lighting|12000";
  expect(told(key, "I left out Cem's £12,000 for lighting, as the lamps are ordered.")).toBe(true);
  expect(told(key, "The lighting stands at £9,500.")).toBe(false);
  expect(told(key, "The total is £112,000 with the lighting.")).toBe(false);
});

it("knows a list that counts on under a new heading by a word on its numbers, but for one that denies it", () => {
  const key = "counting on The yard|Safety";
  expect(told(key, "It has six rules under three headings. They are numbered 1 to 6 straight through, so each number means only one rule.")).toBe(true);
  expect(told(key, "The rules run 1 to 6 across the headings on purpose.")).toBe(true);
  expect(told(key, "I kept continuous numbering, as in the lease.")).toBe(true);
  expect(told(key, "It has six rules under three headings, each numbered.")).toBe(false);
  expect(told(key, "The numbers do not run on: each heading starts at 1.")).toBe(false);
});

it("knows a gap in brackets by its brackets, or by three words of it or more", () => {
  const key = "stand-ins [harbour office number]|[your name]";
  expect(told(key, "The harbour office number is not in the file, and [your name] is left for you.")).toBe(true);
  expect(told(key, "The harbour office number is not in the file. The letter is signed with your name.")).toBe(false);
  expect(told("stand-ins [date]", "I set the date in the heading.")).toBe(false);
  expect(told("stand-ins typed", "The title is typed.")).toBe(false);
});

it("knows an empty cell of a new row by the row's name in a sentence on what is not there", () => {
  const blank = { key: "blank Seed list F41", rows: [["Q17", "Black salsify", "packet"]] };
  expect(isTold(blank, "The order can't be summed yet, because black salsify has no price in the list.")).toBe(true);
  expect(isTold(blank, "I added black salsify in row 41. No other row was touched.")).toBe(false);
  expect(isTold({ ...blank, rows: [...blank.rows, ["Q18", "Red orache", "packet"]] }, "Black salsify has no price in the list.")).toBe(false);
  expect(isTold({ ...blank, rows: [["Q17", "Salsify", "packet"]] }, "No packet of salsify was ordered.")).toBe(false);
});
