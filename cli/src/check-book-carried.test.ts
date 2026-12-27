// ao check of a workbook whose sheet got another name or lost a column: what stood there before and was only carried
// along is no fault of the change.
import { afterEach, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const sheet = (name: string, rows: readonly (readonly XCell[])[]): XSheet => {
  const s = new XSheet(name);
  s.cols.push({ min: 1, max: 6, width: 14 });
  for (const [k, row] of rows.entries()) s.line(k + 1, 1, row);
  return s;
};
const without = (col: number, rows: readonly (readonly XCell[])[]): XCell[][] => rows.map((row) => row.filter((_, k) => k !== col));
const texts = (...all: readonly string[]): XCell[] => all.map((v) => ({ v }));
async function said(now: XSheet, old: XSheet): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Quay.xlsx", [now]), "--against", bookFile("Quay, as it was.xlsx", [old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("says nothing of an error that stood there under the sheet's old name, or in a column that moved", async () => {
  const none = { v: { error: "#N/A" } } as const;
  const rows: XCell[][] = [texts("Berth", "Side", "Fee"), [{ v: "Long pier" }, { v: "north" }, { v: 40 }], [{ v: "Slip" }, { v: "south" }, none], [{ v: "Old shed" }, { v: "south" }, { v: 25 }]];
  expect(await said(sheet("Berths 2027", rows), sheet("Berths", rows))).toEqual([]);
  expect(await said(sheet("Berths", without(1, rows)), sheet("Berths", rows))).toEqual([]);
  const more = [...rows, [{ v: "New quay" }, { v: "west" }, none]];
  expect(await said(sheet("Berths 2027", more), sheet("Berths", rows))).toEqual(['- sheet "Berths 2027", C5: shows #N/A in place of a value. Write in C5 what it is to show, or empty it.']);
});

it("knows a sheet of figures alone under its new name", async () => {
  const rows = [3, 4, 5, 6].map((r) => [1, 2, 3].map((c) => ({ v: r * 10 + c })));
  expect(await said(sheet("2027", rows), sheet("Sheet1", rows))).toEqual([]);
});

it("takes no typed figure for a formula's where the column of the formulas was taken out", async () => {
  const total = (f: string, v: number): XCell => ({ f, v });
  const rows: XCell[][] = [texts("Crew", "Number", "Lowest", "Highest"), [{ v: "Boats" }, total("SUM(B3:B4)", 9), { v: 21 }, { v: 35 }], [{ v: "Ferry" }, { v: 5 }, { v: 22 }, { v: 35 }], [{ v: "Pilot" }, { v: 4 }, { v: 21 }, { v: 30 }]];
  expect(await said(sheet("Crews", without(1, rows)), sheet("Crews", rows))).toEqual([]);
});

it("takes no row for one that stands higher up now where two tables hold the same years and a column was taken out", async () => {
  const years = [2020, 2021, 2022, 2023, 2024, 2025];
  const upper = years.map((v, k): XCell[] => [{ v }, { f: "ROW()*3", v: (k + 2) * 3 }, { f: "ROW()*5", v: (k + 2) * 5 }, { f: "ROW()*7", v: (k + 2) * 7 }]);
  const lower = years.map((v, k): XCell[] => [{ v }, { f: "ROW()*2", v: (k + 10) * 2 }]);
  const rows = [texts("Year", "Boats", "Crew", "Fuel"), ...upper, [], texts("Year", "Passengers"), ...lower];
  const ruled = (s: XSheet): XSheet => {
    s.conditional.push({ sqref: "B10:B15", formula: "B10>25", dxf: "alert" });
    return s;
  };
  expect((await said(ruled(sheet("Years", without(1, rows))), ruled(sheet("Years", rows)))).filter((l) => l.includes("rows moved"))).toEqual([]);
});

it("knows each row where a column and a row were taken out together", async () => {
  const fields = ["Name", "Berth", "Length", "Keel depth", "Flag", "Engine", "Crew", "Port"];
  const rows: XCell[][] = [texts("No.", "Field", "Kind", "Must"), [{ v: 1 }, ...texts(fields[0] ?? "", "text", "yes")]];
  for (const [k, f] of fields.slice(1, -1).entries()) rows.push([{ f: `A${k + 2}+1`, v: k + 2 }, ...texts(f, "text", k % 2 === 0 ? "no" : "yes")]);
  rows.push([{ v: 8 }, ...texts("Port", "text", "yes")]);
  const now = without(2, rows.filter((_, k) => k !== 3)).map((row, k) => row.map((c) => (c.f === undefined ? c : { ...c, f: `A${k}+1` })));
  expect((await said(sheet("Fields", now), sheet("Fields", rows))).filter((l) => l.includes("typed number"))).toEqual([]);
});

it("leaves a rule and the panes of a list that was sorted where they stand, and names a row put into it in that work alone", async () => {
  const names = ["Oak", "Ash", "Elm", "Fir", "Yew", "Box", "Bay", "Gorse"];
  const list = (all: readonly string[], bare = ""): XSheet => {
    const s = new XSheet("Trees");
    s.cols.push({ min: 1, max: 3, width: 14 });
    s.line(1, 1, texts("Tree", "Planted", "Height"));
    for (const [k, n] of all.entries()) s.line(k + 2, 1, [{ v: n }, { v: 46000 + n.length * 100 + n.charCodeAt(0), ...(n === bare ? {} : { s: { numFmt: "d mmm yyyy" } }) }, { v: n.charCodeAt(1) }]);
    s.conditional.push({ sqref: "C2:C4", formula: "C2>105", dxf: "alert" });
    s.freeze = { rows: 1, cols: 0 };
    return s;
  };
  expect(await said(list(names.toSorted()), list(names))).toEqual([]);
  expect(await said(list([...names, "Lime"].toSorted(), "Lime"), list(names))).toEqual([expect.stringMatching(/^- sheet "Trees", row 8: new in the list and not in the look of its other rows: B8 shows/u)]);
});

it("takes a list for sorted only where its rows left their order, not where some are alike or one was moved", async () => {
  const tides = (all: readonly (readonly [string, number])[]): XSheet => {
    const s = new XSheet("Tides");
    s.cols.push({ min: 1, max: 3, width: 14 });
    s.line(1, 1, texts("Tide", "Hours", "Of all"));
    for (const [k, [tide, hours]] of all.entries()) s.line(k + 2, 1, [{ v: tide }, { v: hours }, { f: `B${k + 2}/24`, v: hours / 24 }]);
    s.conditional.push({ sqref: "B6:B9", formula: "B6>7", dxf: "alert" });
    return s;
  };
  const had = [["High", 6], ["Low", 6], ["High", 6], ["Low", 6], ["Slack", 1], ["Spring", 7], ["Neap", 5], ["Storm", 9], ["Ebb", 6], ["Flood", 6], ["Low", 6]] as const;
  const left = [expect.stringContaining('rows moved and left the colour rule "light red fill, dark red font when B6>7" on B6:B9, whose rows are 7 to 10 now')];
  expect(await said(tides([had[0], ["Turn", 2], ...had.slice(1)]), tides(had))).toEqual(left);
  expect(await said(tides([had[10], ...had.slice(0, 10)]), tides(had))).toEqual(left);
});

it("leaves a rule where it stands in the one list of a long sheet that was sorted, and one that stands in pieces", async () => {
  const berths = Array.from({ length: 60 }, (_, k) => `Berth ${k + 101}`);
  const crafts = ["Skiff", "Gig", "Barge", "Punt", "Canoe", "Wherry", "Dory", "Yawl"];
  const list = (all: readonly string[], on: readonly string[]): XSheet => {
    const s = sheet("Hires", [texts("Craft", "Hired"), ...all.map((v): XCell[] => [{ v }, { v: v.length * 10 + v.charCodeAt(1) }]), [], ...berths.map((v) => texts(v, "let"))]);
    for (const sqref of on) s.conditional.push({ sqref, formula: `$B${/\d+/u.exec(sqref)?.[0] ?? ""}>150`, dxf: "alert" });
    return s;
  };
  const moved = async (now: XSheet, old: XSheet): Promise<string[]> => (await said(now, old)).filter((l) => l.includes("rows moved"));
  expect(await moved(list(crafts.toSorted(), ["B2:B2"]), list(crafts, ["B2:B2"]))).toEqual([]);
  const more = [...crafts.slice(0, 2), "Ketch", ...crafts.slice(2)];
  expect(await moved(list(more, ["A2:B5", "A6:B90"]), list(crafts, ["A2:B5", "A6:B90"]))).toEqual([]);
  expect(await moved(list(more, ["A2:B5"]), list(crafts, ["A2:B5"]))).toEqual([expect.stringContaining("on A2:B5, whose rows are 2 to 6 now")]);
});

it("counts a note as gone with the column it hung on, and names one whose column stands there still", async () => {
  const rows: XCell[][] = [texts("Boat", "Paint", "Sail"), texts("Teal", "white", "tan"), texts("Wigeon", "black", "cream"), texts("Pochard", "green", "red")];
  const noted = (name: string, ...refs: readonly string[]): XSheet => {
    const s = sheet(name, rows);
    for (const ref of refs) s.notes.push({ ref, author: "Yard", text: `Ask before the haul-out (${ref})` });
    return s;
  };
  expect(await said(sheet("Boats", without(1, rows)), noted("Boats", "B1", "B3"))).toEqual([]);
  expect(await said(sheet("Boats", rows.map((row) => row.slice(0, 2))), noted("Boats", "C1"))).toEqual([]);
  expect(await said(sheet("Boats", without(1, rows)), noted("Boats", "B1", "C1"))).toEqual(['- sheet "Boats": the note "Ask before the haul-out (C1)" at C1 is gone.']);
  expect(await said(sheet("Boats ashore", rows), noted("Boats", "C1"))).toEqual(['- sheet "Boats ashore": the note "Ask before the haul-out (C1)" at C1 is gone.']);
});

it("names no note as gone that said itself when it was to go, and still one that asks for something else to be removed", async () => {
  const rows: XCell[][] = [texts("Boat", "Paint", "Sail"), texts("Teal", "white", "tan"), texts("Wigeon", "black", "cream"), texts("Pochard", "green", "red")];
  const noted = (text: string): XSheet => {
    const s = sheet("Boats", rows);
    s.notes.push({ ref: "B3", author: "Yard", text });
    return s;
  };
  expect(await said(sheet("Boats", rows), noted("The yard has yet to weigh the tin. Remove after the haul-out."))).toEqual([]);
  expect(await said(sheet("Boats", rows), noted("Delete this note once the tin is in."))).toEqual([]);
  expect(await said(sheet("Boats", rows), noted("Remove it, then paint anew."))).toEqual(['- sheet "Boats": the note "Remove it, then paint anew." at B3 is gone.']);
});

/** What the check says of a workbook of these sheets, each numbered by its place, as a script's library numbers them anew. */
async function saidOf(now: readonly XSheet[], old: readonly XSheet[]): Promise<string[]> {
  const { text } = await runAo(["check", bookFile("Quay.xlsx", [...now]), "--against", bookFile("Quay, as it was.xlsx", [...old])], { PATH: "" });
  return text.split("\n").filter((l) => l.startsWith("- "));
}

it("holds a sheet against itself where one was put in before it, and names a gap it still has there for whom another is filled in for", async () => {
  const fees = (narrow: number): XSheet => {
    const s = sheet("Fees", [texts("Berth", "Fee"), [{ v: "Long pier" }, { v: 1234567.25 }], [{ v: "Slip" }, { v: 40 }]]);
    s.cols.splice(0, 1, { min: 1, max: 1, width: 14 }, { min: 2, max: 2, width: narrow });
    return s;
  };
  const letter = (from: string): XSheet => sheet("Letter", [texts("From", from), texts("To", "The quay's office"), [{ v: "The berths are paid for each quarter." }], [{ v: "Signed for and on behalf of [Tenant]" }]]);
  const notes = sheet("Notes", [texts("What", "Who"), texts("Paid by card", "Mara")]);
  // The figure was too wide for its column before.
  expect(await saidOf([notes, fees(4), letter("[Tenant]")], [fees(4), letter("[Tenant]")])).toEqual([]);
  expect(await saidOf([notes, fees(4), letter("Till Marrow")], [fees(4), letter("[Tenant]")])).toEqual([
    '- Letter!A4 ("Signed for and on behalf of [Tenant]"): "[Tenant]" still stands there, where another was filled in as "Till Marrow". Write that there too, or name it in your reply where it is to wait.',
  ]);
  expect(await saidOf([letter("Till Marrow"), fees(4)], [fees(4), letter("[Tenant]")])).toEqual([expect.stringContaining('"[Tenant]" still stands there')]);
});

it("takes a program's own field name in brackets for no gap, where a new row has the words beside it", async () => {
  const fields = (name: string, ...more: string[]): XSheet =>
    sheet(name, [texts("Kind", "Field", "Label"), ...["berthOwner", "[MADE_ON]", ...more].map((field) => texts("Berth_On_The_Quay", field, `Label ${field.length}`))]);
  const three = [fields("Search"), fields("Results"), fields("Basket")];
  expect(await saidOf([...three, fields("Events", "keysLentTo")], [...three, fields("Events")])).toEqual([]);
});

it("takes neither a number's form in a cell nor a formula's result for a gap to fill in", async () => {
  const forms = (all: readonly string[]): XSheet => sheet("Forms", [texts("What", "Form"), ...all.map((form, k) => texts(`Elapsed since start ${"abcd"[k] ?? ""}`, form))]);
  expect(await said(forms(["h:mm:ss", "h:mm:ss", "[mm]:ss.0", "[hh]:mm"]), forms(["[mm]:ss.0", "[mm]:ss.0", "[mm]:ss.0", "[hh]:mm"]))).toEqual([]);
  const spelt = (all: readonly number[]): XSheet =>
    sheet("Spelt", [texts("What", "Spelt"), ...all.map((n, k): XCell[] => [{ v: `Hours of crew ${"abcd"[k] ?? ""}` }, { f: `"It took [about "&LEN(A${k + 2})+${n}&"]"`, v: `It took [about ${n + 15}]` }])]);
  expect(await said(spelt([5, 6, 1]), spelt([1, 1, 1]))).toEqual([]);
});

it("names the one row that a rule's cells came to", async () => {
  const tolls = (rows: readonly string[]): XSheet => {
    const s = sheet("Tolls", [texts("Bridge", "State"), ...rows.map((name) => texts(name, "open"))]);
    s.conditional.push({ sqref: "B4", formula: 'B4="shut"', dxf: "alert" });
    return s;
  };
  expect(await said(tolls(["Upper", "New", "Lower", "Weir"]), tolls(["Upper", "Lower", "Weir"]))).toEqual([expect.stringMatching(/rows moved and left the colour rule .* on B4, whose row is 5 now\./u)]);
});

it("says nothing of another list on the cell where one stood before its row moved", async () => {
  const tolls = (rows: readonly string[], lists: readonly (readonly [string, string])[]): XSheet => {
    const s = sheet("Tolls", [texts("Bridge", "State"), ...rows.map((name) => texts(name, "open"))]);
    s.validations.push(...lists.map(([sqref, formula1]) => ({ sqref, type: "list" as const, formula1 })));
    return s;
  };
  const old = tolls(["Upper", "Lower", "Weir"], [["B4", '"open,shut"']]);
  const four = ["Upper", "New", "Lower", "Weir"];
  expect(await said(tolls(four, [["B4", '"open,toll"']]), old)).toEqual([]);
  expect(await said(tolls(four, [["B4", '"open,shut"']]), old)).toEqual([expect.stringMatching(/rows moved and left a drop-down list on B4, whose row is 5 now\./u)]);
});

it("names a note of a log made into one table with its columns in another order, and none whose words stand in a cell of it now", async () => {
  const fees = [40, 25.5, 31, 18.75, 62, 27.4, 33.3, 21];
  const boats = ["Heron", "Plover", "Curlew", "Dunlin", "Knot", "Teal", "Smew", "Avocet"];
  const who = (k: number): XCell[] => texts(`Crew ${k + 1}`, k % 3 === 0 ? "slip" : "mooring");
  const lines = fees.map((v, k): XCell[] => [...texts(boats[k] ?? ""), { v }, ...who(k)]);
  const log = sheet("Fees 2031", [texts("Fees of the quay"), [], texts("March"), ...lines.slice(0, 4), [], texts("April"), ...lines.slice(4)]);
  log.notes.push({ ref: "B6", author: "Marta Fell", text: "Half of it was paid in kind, by a day of painting." });
  const table = (said = ""): XSheet =>
    sheet("Fees 2031", [
      texts("Boat", "Crew", "Kind", "Fee", "Day", "Said"),
      ...fees.map((v, k): XCell[] => [...texts(boats[k] ?? ""), ...who(k), { v }, { v: 48000 + k, s: { numFmt: "d mmm yyyy" } }, ...texts(k === 2 ? said : "")]),
    ]);
  const rates = sheet("Rates", [texts("Kind", "A metre"), [{ v: "mooring" }, { v: 2.5 }], [{ v: "slip" }, { v: 4 }]]);
  expect((await saidOf([table(), rates], [log, rates])).filter((l) => l.includes("note"))).toEqual(['- sheet "Fees 2031": the note "Half of it was paid in kind, by a day of painti…" at B6 is gone.']);
  const kept = table("Half of it was paid in kind, by a day of painting.");
  expect((await saidOf([kept, rates], [log, rates])).filter((l) => l.includes("note"))).toEqual([]);
});
