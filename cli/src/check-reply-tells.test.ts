// What a reply has told already is not said again at the turn's end: what went, by the names people have for it, and
// what one person's copy has and the joined file lacks.
import { isTold, type Finding } from "@agentic-office/service/ao/check";
import { expect, it } from "vitest";

const told = (key: string, reply: string): boolean => isTold({ key }, reply);
type Thing = NonNullable<Finding["gone"]>[number];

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

it("knows changes that a reply says were accepted or rejected, and none that are still to be", () => {
  const changes = "gone tracked change the text a|tracked change the text b";
  expect(told(changes, "I accepted your wording edits and Mia's prices, but not the surcharge.")).toBe(true);
  expect(told(changes, "**Changes accepted or rejected**\n- All the wording is in.")).toBe(true);
  expect(told(changes, "My changes are tracked, so they can be accepted or rejected in Word.")).toBe(false);
  expect(told(changes, "I have not accepted any of the changes.")).toBe(false);
});

it("knows what went by a list under a line that says so", () => {
  const key = "gone comment the text a|comment the text b";
  expect(told(key, "**Internal material removed**\n\n- All the comments and the margin column.\n- The page of costs.")).toBe(true);
  expect(told(key, "I took these out:\n1. The page of costs.\n2. The three comments.")).toBe(true);
  expect(told(key, "**What I did not remove**\n- The comments.")).toBe(false);
  expect(told(key, "**Removed**\n- The page of costs.\n\nThe comments are for you to read.")).toBe(false);
  expect(told(key, "**Removed**\n- The page of costs. I kept the comments.")).toBe(false);
});

it("knows what a reply says was withheld or redacted, in a table under such a line too", () => {
  const key = 'gone chart slide 7 "Offers" chart';
  expect(told(key, "**What I withheld**\n\n| Slide | Names | Prices |\n|---|---|---|\n| 2 | The clerk's name | |\n| 7 and notes | | Chart and the sheet behind it |\n\nThe rest stands.")).toBe(true);
  expect(told(key, "The chart on slide 7 is withheld, as it gives each yard's price.")).toBe(true);
  expect(told(key, "I redacted the chart on slide 7 and both names.")).toBe(true);
  expect(told(key, "I made a redacted copy, and the charts are as they were.")).toBe(false);
  expect(told(key, "The chart is in `Offers - redacted.pptx`.")).toBe(false);
  expect(told("gone note page 2 Exemption", "I put a note by each passage withheld, in `Offers - with withholding notes.pdf`.")).toBe(false);
  expect(told(key, "**What I withheld**\n\n| Slide | Names |\n|---|---|\n| 2 | The clerk's name |\n\nThe chart on slide 7 shows the total alone.")).toBe(false);
  expect(told(key, "**What I changed**\n\n| Slide | Change |\n|---|---|\n| 7 | Chart redrawn |")).toBe(false);
});

it("knows a change left out of a joined file by its row and its figure, however that is written", () => {
  const key = "not joined in Lighting|12000";
  expect(told(key, "I left out Cem's £12,000 for lighting, as the lamps are ordered.")).toBe(true);
  expect(told(key, "The lighting stands at £9,500.")).toBe(false);
  expect(told(key, "The total is £112,000 with the lighting.")).toBe(false);
});

it("knows text boxes that went by their words, where a sentence on what went names half of them", () => {
  const on = (kind: Thing["kind"], ...texts: string[]): Thing[] => texts.map((t) => ({ kind, home: 'slide 6 "Dates"', same: t, words: t, place: "", beside: [] }));
  const toldOf = (things: readonly Thing[], reply: string): boolean => isTold({ key: `gone ${things.map((t) => `${t.kind} ${t.home} ${t.same}`).join("|")}`, gone: things }, reply);
  const key = on("text box", "Green: done. Red: late. Grey: still to come.");
  expect(toldOf(key, 'The "Green / Red / Grey" key isn\'t needed any more, so I removed it.')).toBe(true);
  expect(toldOf(key, "The red diamond is gone, as the roof is done.")).toBe(false);
  expect(toldOf(key, 'I didn’t remove the "Green / Red / Grey" key.')).toBe(false);
  expect(toldOf(key, "I removed the colour keys on slides 3 and 6, because the words now do that job.")).toBe(true);
  expect(toldOf(key, "I removed the logo on slide 6.")).toBe(false);
  expect(toldOf(on("text box", "The green gate is shut."), "I removed the colour key.")).toBe(false);
  const cards = on("text box", "Hedges", "How the hedges are laid.", "Ditches", "How the ditches are dug.");
  expect(toldOf(cards, "The overview shows the walls alone now: Hedges and Ditches are gone.")).toBe(true);
  expect(toldOf(cards, "Hedges are gone from the overview.")).toBe(false);
  expect(toldOf(on("sheet", "Ditches"), "Hedges and Ditches are gone from the overview.")).toBe(false);
  expect(toldOf([...cards, ...on("picture", "The mill")], "Hedges and Ditches are gone from the overview.")).toBe(false);
});

it("knows a sheet that went where the reply says that it is out, and not where one is out of date", () => {
  const key = "gone sheet the workbook Mooring sums";
  expect(told(key, "The file is ready to send. Your sums tab is out, and the form is dated 4 May.")).toBe(true);
  expect(told(key, "The Mooring sums sheet is out of date.")).toBe(false);
  expect(told(key, "The sums tab is out-of-date, so I left it.")).toBe(false);
});

it("knows a file's name with an old version by a sentence on the name", () => {
  const key = "named P2 P4";
  expect(told(key, 'The **file name still ends in "P2"**. You may want to rename it.')).toBe(true);
  expect(told(key, "Rename it to P4 if you want.")).toBe(true);
  expect(told("named v9 v10", "- **File name:** still v9.")).toBe(true);
  expect(told(key, "The header reads P4 now, to match the drawing.")).toBe(false);
  expect(told(key, "The file name still has the old client in it.")).toBe(false);
});

it("knows a paragraph changed without a record by its words, where the reply says that a change is not tracked", () => {
  const key = "unrecorded The gate is locked at 7 pm, and the key han";
  expect(told(key, 'The last clause now says "locked at 7 pm" as plain text, not a tracked change.')).toBe(true);
  expect(told(key, 'I accepted the hour outright, so it no longer shows as a tracked change: the gate is "locked at 7 pm".')).toBe(true);
  expect(told(key, 'The last clause now says "locked at 7 pm".')).toBe(false);
  expect(told(key, "The title in the file's properties is a direct edit, not tracked.")).toBe(false);
  expect(told(`${key}|Dogs stay on the lead at all times`, 'The gate is "locked at 7 pm" now, not a tracked change.')).toBe(false);
});

it("knows a paragraph changed without a record by the few words put in, beside what the reply says of the record", () => {
  const key = "unrecorded The fair began around 1,250 years ago, on t\t1,250";
  const says = "- **When it began:** Marta's 1,250 is now in the text as plain wording, not a tracked change.";
  expect(told(key, `The file is saved.\n${says}`)).toBe(true);
  expect(told(key, "- The date reads 1,250 now.\n- The heading is a direct edit, not tracked.")).toBe(false);
  expect(told(key, "The year 1,2500 is not a tracked change.")).toBe(false);
  expect(told("unrecorded The key hangs in the shed\tin", "The word in the title is not a tracked change.")).toBe(false);
  expect(told("unrecorded The key hangs in the shed by\tthe old pump house door", "It hangs by the old pump house now, untracked.")).toBe(true);
});

it("knows a day that is not its date's by the date with another day's name", () => {
  const key = "wrong day the text Friday 5 May 2027";
  expect(told(key, "Your letter says Friday 5 May, which is a Wednesday next year: I left it for you.")).toBe(true);
  expect(told(key, "The supper is on Friday 5 May 2027.")).toBe(false);
  expect(told(`${key}|Monday 7 June 2027`, "5 May is a Wednesday.")).toBe(false);
});

it("knows a line of the contents whose page went by a sentence on what the contents still list", () => {
  const key = "still listed 0 the hoist";
  expect(told(key, "The contents page still lists The hoist, page 4: tell me if you want the line taken out.")).toBe(true);
  expect(told(key, "I took page 4 out, and the page numbers are as they were.")).toBe(false);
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

it("knows gaps of fewer words by a sentence, or a list under a head, on what is to be filled in", () => {
  const key = "stand-ins [Boat owner’s address]|[Postcode]|[Date of posting]";
  const list = "- Boat owner's address and postcode.\n- Date of posting. The month runs from this date.";
  expect(told(key, `**Fill in the yellow gaps, then take the colour off** (these are not in the file):\n${list}`)).toBe(true);
  expect(told(key, "There are gaps for the boat owner's address, the postcode and the date of posting.")).toBe(true);
  expect(told(key, `**What I put in:**\n${list}`)).toBe(false);
  expect(told(key, "Fill in the postcode and the date of posting.")).toBe(false);
  expect(told("stand-ins [date]", "I filled in the date.")).toBe(false);
  expect(told("stand-ins [date]", "The date is set, and no gaps are left.")).toBe(false);
  expect(told("stand-ins [date]", "I replaced the gaps with the name and the date.")).toBe(false);
});

it("knows gaps that a sentence counts, with a word of each", () => {
  const key = "stand-ins [Link to the chart, to be added before the fair]|[Name and number for questions about the berths, to be added]";
  expect(told(key, "**Two placeholders:** a link to the harbour's chart (section 3) and somebody to ask questions (section 5).")).toBe(true);
  expect(told(key, "There are 2 gaps to be filled: the link and whom to ask questions.")).toBe(true);
  expect(told(key, "**One placeholder:** a link to the harbour's chart, for questions on the way.")).toBe(false);
  expect(told(key, "Two placeholders are left in the notes.")).toBe(false);
  expect(told(key, "The two placeholders for the link and the questions are filled now.")).toBe(false);
});

it("knows an empty cell of a new row by the row's name in a sentence on what is not there", () => {
  const blank = { key: "blank Seed list F41", rows: [["Q17", "Black salsify", "packet"]] };
  expect(isTold(blank, "The order can't be summed yet, because black salsify has no price in the list.")).toBe(true);
  expect(isTold(blank, "I added black salsify in row 41. No other row was touched.")).toBe(false);
  expect(isTold({ ...blank, rows: [...blank.rows, ["Q18", "Red orache", "packet"]] }, "Black salsify has no price in the list.")).toBe(false);
  expect(isTold({ ...blank, rows: [["Q17", "Salsify", "packet"]] }, "No packet of salsify was ordered.")).toBe(false);
});

it("knows a note that no longer holds by its cell", () => {
  const key = "note typed I13";
  expect(told(key, "- The note on the September grant (Takings I13) still says the figure is typed in. It is a formula now.")).toBe(true);
  expect(told(key, "Takings I13 is a formula now.")).toBe(false);
  expect(told(key, "The note on I1 is as it was.")).toBe(false);
});

it("knows a note that speaks to somebody by three words of it in a row, but for the name", () => {
  const key = "speaks to Piers, can you mend these before Friday?";
  expect(told(key, 'Still in the file: Odalys\'s note on page 6 ("Piers, can you mend these…"), which you may want out.')).toBe(true);
  expect(told(key, "All notes by Piers are out. Can you look at page 6?")).toBe(false);
  expect(told("speaks to Thanks Piers", "Thanks. Piers has no notes left in it.")).toBe(false);
});

it("formulas that are typed numbers now", () => {
  const key = "typed over Glazes";
  for (const reply of [
    "The copy for the shop holds values, not formulas, so nobody sees how a price is made.",
    "It is values only.",
    "I replaced all the formulas with their values.",
    "**Formulas became values:** every price is a number now.",
    "Column D has fixed figures now, as you asked.",
  ])
    expect(told(key, reply), reply).toBe(true);
  for (const reply of ["I replaced the typed values in column D with formulas.", "I changed the formula in D4 to add up all six rows.", "All 40 formulas come to the values they had.", "The figure only runs to June.", "The takings are in column D."]) expect(told(key, reply), reply).toBe(false);
});

it("knows codes that a reply says stand without their zeros, and answers that it says are blank", () => {
  const [zeros, answers] = ["lost zeros Berths/Berth no", "answers emptied Berths/Faults"];
  expect(told(zeros, "The berth numbers are plain numbers now, without their leading zeros.")).toBe(true);
  expect(told(zeros, "I removed the leading zeros, as you asked.")).toBe(true);
  expect(told(zeros, "The berth numbers kept their leading zeros.")).toBe(false);
  expect(told(zeros, "The list has 40 berths, none without a boat.")).toBe(false);
  expect(told(answers, 'Where the list said "None", the cell is blank.')).toBe(true);
  expect(told(answers, "Three cells are blank, as nobody gave a berth.")).toBe(false);
  expect(told(answers, 'Two boats say "None" under Faults.')).toBe(false);
});
