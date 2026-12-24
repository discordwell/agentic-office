// What a document says of its own versions once a save changed it: the version in its header that the first page no
// longer gives, a record of versions whose newest row knows nothing of the change, a "Last updated" that is older than
// it. Said once, with the row or the words to write, and not where the record is kept up or nothing it speaks of changed.
import { afterEach, describe, expect, it } from "vitest";
import { inserted, removeCopies } from "./testing/files.ts";
import { left, next, open, para, put, table } from "./testing/untrue.ts";
import { wordFile } from "./testing/word.ts";

afterEach(removeCopies);

const RECORD = ["Version | Date | What changed", "3.0 | 4 June 2019 | First issue", "3.1 | 2 March 2020 | New lamps"];
/** Yard rules, version 3.1, with a header, a table of its dates, two rules and a record of versions. */
const rules = (record: readonly string[] = RECORD, header = "Yard rules, version 3.1, 2 March 2020"): string =>
  wordFile(
    "Yard rules.docx",
    [
      table("Version | 3.1", "Date | 2 March 2020"),
      para("Ring the bell twice before the gate is opened."),
      para("Nobody lifts a lamp alone after dark."),
      para("Changes to these rules"),
      ...(record.length === 0 ? [] : [table(...record)]),
    ].join(""),
    para(header),
  );
const newRule = put("Nobody lifts a lamp alone after dark.", "Two people lift each lamp, and both wear gloves.");
const row = (text: string) => inserted("New lamps", text);

describe("a version the document gives itself in two places", () => {
  it("is named with its day where a header still gives the old ones, in one line", async () => {
    expect(
      await left(
        rules(),
        put("| 3.1 |", "| 3.2 |", "Version |"),
        put("2 March 2020", "6 May 2032", "Date |"),
        row("| 3.2 | 6 May 2032 | Two to a lamp |"),
        newRule,
      ),
    ).toEqual([
      '"3.1", changed to "3.2" in body.md line 2, and "2 March 2020", changed to "6 May 2032" in body.md line 3, still stand in header-footer.md line 1 ("Yard rules, version 3.1, 2 March 2020"). Write "3.2" and "6 May 2032" there, unless they mean other things.',
    ]);
  });

  it("is named where only the record has a new row", async () => {
    expect(await left(rules(RECORD, "Yard rules"), newRule, row("| 3.2 | 6 May 2032 | Two to a lamp |"))).toEqual([
      '"3.1", which the new row in body.md line 11 makes "3.2", still stands in body.md line 2 ("Version | 3.1"). Write "3.2" there, unless it means another version.',
      '"2 March 2020", which the new row in body.md line 11 makes "6 May 2032", still stands in body.md line 3 ("Date | 2 March 2020"). Write "6 May 2032" there, unless it means another date.',
    ]);
  });
});

const heading = (text: string, style = "Heading1"): string =>
  para(text).replace("<w:p>", `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr>`);

/** A specification at Issue 2 that quotes a guide for the quay, at Revision F, in an appendix. */
const quoting = (): string =>
  wordFile(
    "Slipway specification.docx",
    [
      heading("Slipway specification", "Title"),
      table("Issue | Date | Purpose", "1 | 3 May 2020 | Comment", "2 | 9 June 2020 | Tender"),
      heading("Scope"),
      para("The slipway is rebuilt in oak."),
      heading("Appendix A Quay guide"),
      para("Revision F, March 2020"),
      table("Rev | Date | Change", "E | May 2019 | First issue", "F | March 2020 | Lamps"),
      para("Cranes stop at 6 pm on every day of the week."),
    ].join(""),
  );
const revised = [put("Revision F, March 2020", "Revision G"), put("stop at 6 pm on every day", "stop at 5 pm on each working day")];

describe("a version of a document quoted in the file", () => {
  it("is none of the file's own, whose record is not asked for a row of it", async () => {
    expect(await left(quoting(), ...revised, inserted("| Lamps |", "| G | July 2020 | Crane hours |"))).toEqual([]);
  });

  it("is asked for in the quoted document's record, by the heading it stands under", async () => {
    expect(await left(quoting(), ...revised)).toEqual([
      'body.md line 13 ("F | March 2020 | Lamps"): the record of versions ends there, and "Appendix A Quay guide" now calls itself G. Write a row for G under it, or say in your reply that it has none.',
    ]);
  });

  it("does not move with the file's own", async () => {
    const file = wordFile(
      "Slipway specification.docx",
      [
        heading("Slipway specification", "Title"),
        para("Issue 2, 9 June 2020"),
        table("Issue | Date | Purpose", "1 | 3 May 2020 | Comment", "2 | 9 June 2020 | Tender"),
        heading("Appendix A Quay guide"),
        para("Revision 2, 9 March 2020"),
        para("Cranes stop at 6 pm on every day of the week."),
      ].join(""),
    );
    expect(await left(file, inserted("| Tender |", "| 3 | 6 May 2032 | Oak |"), put("Issue 2, 9 June 2020", "Issue 3, 6 May 2032"))).toEqual([]);
  });
});

describe("a day of review of its own in each section", () => {
  const sections = (style: (text: string) => string): string =>
    wordFile(
      "Yard book.docx",
      [
        heading("Yard book", "Title"),
        ...[
          ["1. Purpose", "September 2020", "This book is for whoever has a key to the yard."],
          ["2. Lamps", "March 2020", "Nobody lifts a lamp alone after dark."],
          ["3. Ropes", "June 2019", "Ropes are looked over each spring."],
        ].flatMap(([head = "", day = "", text = ""]) => [style(head), para(`Last reviewed: ${day}`), para(text)]),
      ].join(""),
    );

  it("is named where that section changed, and the others' are not", async () => {
    expect(await left(sections(heading), newRule)).toEqual([
      'body.md line 6 ("Last reviewed: March 2020"): it does not know of what this work changed. Write the new date there if this work was such a review, or say in your reply that it stays.',
    ]);
  });

  it("is not named where nothing shows which lines are whose", async () => {
    expect(await left(sections(para), newRule)).toEqual([]);
  });

  it("is not named for a section put in with one of its own", async () => {
    const add = inserted("each spring", "# 4. Gates\n\nLast reviewed: May 2032\n\nThe gate is shut by whoever comes last.");
    expect(await left(sections(heading), add)).toEqual([]);
  });
});

describe("a record of versions that does not know of the work", () => {
  it("is named by its newest row, once in the work", async () => {
    const file = rules();
    expect(await left(file, newRule)).toEqual([
      'body.md line 10 ("3.1 | 2 March 2020 | New lamps"): the record of versions ends there, with no row for this work. Write one under it with the version, the date and what changed, or say in your reply that it has none.',
    ]);
    expect(await next(file, put("Ring the bell twice", "Ring the brass bell three times"))).toEqual([]);
  });

  it("is asked for the version the document now gives itself, above its newest row where that stands first", async () => {
    const newestFirst = [RECORD[0] ?? "", RECORD[2] ?? "", RECORD[1] ?? ""];
    expect(await left(rules(newestFirst, "Yard rules"), newRule, put("| 3.1 |", "| 3.2 |", "Version |"))).toEqual([
      'body.md line 9 ("3.1 | 2 March 2020 | New lamps"): the record of versions ends there, and the file now calls itself 3.2. Write a row for 3.2 above it, or say in your reply that it has none.',
    ]);
  });

  it("is a line that dates the last change where the document keeps no other", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [para("Last updated 2 March 2020"), para("Nobody lifts a lamp alone after dark."), para("Ring the bell twice.")].join(""),
    );
    expect(await left(file, newRule)).toEqual([
      'body.md line 1 ("Last updated 2 March 2020"): it does not know of what this work changed. Write the new date there, and the new version if it has one, or say in your reply that it stays.',
    ]);
  });

  it("is not named once it has a row for the work, whatever the rest says", async () => {
    expect(
      await left(rules(RECORD, "Yard rules"), newRule, row("| 3.1a | 2 March 2020 | Two to a lamp |"), put("| 3.1 |", "| 3.1a |", "Version |")),
    ).toEqual([]);
  });

  it("is not named where its newest row waits for its day, whatever days its words speak of", async () => {
    const waits = ["Version | Date | What changed", "3.0 | 4 June 2019 | First issue", "3.1 | 2 March 2020 | New lamps", "3.2 | | Two to a lamp from 6 May 2021"];
    expect(await left(rules(waits, "Yard rules"), newRule)).toEqual([]);
    const first = ["Version | Date | What changed", "3.2 | | Two to a lamp from 6 May 2021", "3.1 | 2 March 2020 | New lamps", "3.0 | 4 June 2019 | First issue"];
    expect(await left(rules(first, "Yard rules"), newRule)).toEqual([]);
  });

  it("is not named for a typo put right or a blank filled in", async () => {
    const file = wordFile(
      "Yard rules.docx",
      [para("Key holder: ________"), para("Ring the bel twice."), para("Bring gloves."), table(...RECORD)].join(""),
    );
    expect(await left(file, put("________", "Ysolt Fenn of the north gate"), put("bel ", "bell "))).toEqual([]);
  });

  it("is not named where its newest day is today's", async () => {
    const today = new Date().toISOString().slice(0, 10);
    expect(await left(rules([...RECORD, `3.2 | ${today} | Two to a lamp`], "Yard rules"), newRule)).toEqual([]);
  });

  it("is not named where its newest version is still to come", async () => {
    const coming = new Date(Date.now() + 40 * 86_400_000).toISOString();
    expect(await left(rules([...RECORD, `3.2 | ${coming.slice(0, 10)} | For tender`], "Yard rules"), newRule)).toEqual([]);
    const month = new Date(Date.now() + 70 * 86_400_000).toLocaleString("en-GB", { month: "long", year: "numeric", timeZone: "UTC" });
    expect(await left(rules([...RECORD, `3.2 | ${month} | For tender`], "Yard rules"), newRule)).toEqual([]);
  });

  it.each(["Draft 2 for review. Owner: Ysolt Fenn. To take effect on 1 January 2031.", "Version 3.1, in force from 2 March 2020", "Fassung 2, gültig ab 2. März 2020"])("is not a version's line with the day it takes effect: %s", async (line) => {
    const file = wordFile("Yard rules.docx", [para(line), para("Nobody lifts a lamp alone after dark."), para("Ring the bell twice.")].join(""));
    expect(await left(file, newRule)).toEqual([]);
  });

  it("is a version's line with its own day, also where the day it takes effect stands behind that", async () => {
    const file = wordFile("Yard rules.docx", [para("Version 3.1, 2 March 2020, in force from 1 May 2020"), para("Nobody lifts a lamp alone after dark."), para("Ring the bell twice.")].join(""));
    expect(await left(file, newRule)).toEqual([expect.stringContaining('body.md line 1 ("Version 3.1, 2 March 2020')]);
  });

  it("is not named for a day that dates no change of the text", async () => {
    const file = wordFile(
      "Yard letter.docx",
      [para("Date: 2 March 2020"), para("Nobody lifts a lamp alone after dark."), para("Yours, Ysolt Fenn")].join(""),
    );
    expect(await left(file, newRule)).toEqual([]);
  });

  it("is no list of issues or of a stock, whatever its labels", async () => {
    const issues = table("Issue | Date raised | Change needed", "Lamp out | 2 March 2020 | New lamp", "Gate stuck | 5 March 2020 | New hinge");
    const stock = table("Date | Lamps | Change since", "2 March 2020 | 40 | +4", "9 March 2020 | 38 | -2");
    const file = wordFile("Yard rules.docx", [para("Nobody lifts a lamp alone after dark."), issues, para("Lamps kept"), stock].join(""));
    expect(await left(file, newRule)).toEqual([]);
  });

  it("is no programme of days", async () => {
    const days = ["5 March 2020: lamps out of the store", "9 March 2020: lamps hung", "12 March 2020: lamps lit"];
    const file = wordFile("Yard rules.docx", [...["Nobody lifts a lamp alone after dark.", "Ring the bell twice.", "Shut the gate.", ...days].map(para)].join(""));
    expect(await left(file, newRule)).toEqual([]);
  });
});
