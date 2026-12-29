// Rows and columns that the lines of a workbook's folder put in and take out: what the save makes of the other lines of the same save.
import { expect, test } from "vitest";
import { newColumns, withRowsPutIn } from "@agentic-office/service/ao/xlsx";
import { formatA1 } from "@agentic-office/types";
import { BLUE, BOLD, book, MONEY, partsOf, PINK, type Given } from "../testing/book.ts";
import { folderSaved, sheetLaidOut, type FolderSaved } from "../testing/folder.ts";

/** The lines, with others put under those that begin with a row's number. */
const under = (lines: readonly string[], put: Readonly<Record<string, readonly string[]>>): string[] => lines.flatMap((l) => [l, ...(put[l.split(" | ")[0] ?? ""] ?? [])]);
const without = (lines: readonly string[], ...rows: number[]): string[] => lines.filter((l) => !rows.some((r) => l.startsWith(`${r} |`)));

const HELD: readonly (readonly [string, number])[] = [["Mallet", 4], ["Chisel", 2], ["Rasp", 1], ["Gouge", 5], ["Awl", 8], ["Vise", 7]];
/** Tools and how many are held in rows 2 to 7, and their sum in row 8. */
const KIT = book([{ name: "Kit", rows: [["Item", "Held"], ...HELD, ["All", { f: "SUM(B2:B7)", v: 27 }]] }]);
const kit = (edit: (lines: string[]) => string[]): Promise<FolderSaved> => folderSaved(KIT, { "sheets/Kit.md": edit });
/** Firings in rows 2 to 5 with their pots and twice as much glaze, and both sums in row 6. */
const kiln = (edit: (lines: string[]) => string[]): Promise<FolderSaved> =>
  folderSaved(book([{ name: "Kiln", rows: [["Firing", "Pots", "Glaze"], ...[2, 3, 4, 5].map((r): Given[] => [`F${r}`, 10 * r, { f: `B${r}*2`, v: 20 * r }]), ["Total", { f: "SUM(B2:B5)", v: 140 }, { f: "SUM(C2:C5)", v: 280 }]] }]), { "sheets/Kiln.md": edit });

test("a formula in a new row's line reads its own row by the new row's number, and every other by the one the folder shows", async () => {
  const two = await kit((ls) => under(ls, { 3: ["+ | Auger | 3 | =B4*10 | =B3*10 | =B7*10 | =B8-B4"], 5: ["+ | Froe | 9 | =B6*10 | =B5*10 | =B7*10 | =B8-B6 | =B4*10"] }));
  expect([two.rows()[3], two.rows()[6], two.not]).toEqual([
    "4 | Auger | 3 | =B4*10 → 30 | =B3*10 → 20 | =B9*10 → 70 | =B10-B4 → 36",
    "7 | Froe | 9 | =B7*10 → 90 | =B6*10 → 50 | =B9*10 → 70 | =B10-B7 → 30 | =B5*10 → 10",
    [],
  ]);
  const lines = ["insert 1 row after 4", "A5: Auger", "B5: 3", "C5: =B5*10", "D5: =B4*10", "E5: =B6*10"];
  for (const edit of [(ls: string[]) => under(without(ls, 2), { 4: lines }), (ls: string[]) => [...under(ls, { 4: lines }), "delete row 2"]])
    expect((await kit(edit)).rows()[3]).toBe("4 | Auger | 3 | =B4*10 → 30 | =B3*10 → 10 | =B6*10 → 80");
  const gone = await kit((ls) => under(without(ls, 2), { 4: ["+ | Auger | 3 | =B2*10"] }));
  expect(gone.not).toEqual([expect.stringContaining('B2 in =B2*10 names row 2 ("Mallet") as laid out, which this save deletes')]);
});

test("a row put in where rows go out is told by the rows it takes the place of, and those below by their numbers before and after", async () => {
  const r = await kit((ls) => under(without(ls, 4, 5), { 3: ["insert 1 row after 4", "A5: Froe", "B5: 5"] }));
  expect(r.structure.map((s) => [s.what, s.moved])).toEqual([
    ["Kit 1 row inserted in the place of rows 4 to 5, which this save deletes; it is now row 4, in region A1:B7", "rows 6 to 8 are now 5 to 7. The total row is 7"],
    ['Kit rows 4 to 5 deleted ("Rasp" and "Gouge"), in region A1:B7', "rows 6 to 8 are now 5 to 7. The total row is 7"],
  ]);
});

test("a row taken out twice goes once, and a line that may mean two rows is given back with a line for each", async () => {
  const r = await kit((ls) => [...under(without(ls, 2), { 3: ["insert 1 row after 3", "A4: Snuff", "B4: 7"] }), "delete row 2", "D4: =B3+B4"]);
  expect(r.rows().slice(0, 4)).toEqual(["1 | Item | Held", "2 | Chisel | 2", "3 | Snuff | 7", "4 | Rasp | 1"]);
  expect(r.not).toEqual([expect.stringContaining("write `D3: =B2+B3` for the new row, or `D4: =B2+B4` for the row that was 4")]);
});

test("a line for a cell of a row that the save takes out is given back, and never written to the row that takes its place", async () => {
  for (const line of ["A3: Adze", "D3: 9"]) {
    const r = await kit((ls) => [...ls, "delete rows 3", line]);
    expect(r.rows().slice(1, 3)).toEqual(["2 | Mallet | 4", "3 | Rasp | 1"]);
    expect(r.not).toEqual([expect.stringContaining("row 3 is one this save deletes")]);
  }
});

test("rows pushed down by rows put in above them are read as those rows by the numbers the inserts give them", async () => {
  const chores = book([{ name: "Tilth", rows: [["No", "Chore", "Days"], [1, "Dig beds", 2], [2, "Lay paths", 3], [3, "Plant hedge", 4], ["", "Days", { f: "SUM(C2:C4)", v: 9 }]] }]);
  const r = await folderSaved(chores, {
    "sheets/Tilth.md": (ls) => under(without(ls, 3, 4), { 2: ["insert 1 row after 2", "3 | 2 | Buy tools | 1", "4 | 3 | Lay paths | 3", "insert 1 row after 4", "5 | 4 | Order gravel | 1", "6 | 5 | Plant hedge | 4"] }),
  });
  expect([r.rows().slice(1), r.not]).toEqual([["2 | 1 | Dig beds | 2", "3 | 2 | Buy tools | 1", "4 | 3 | Lay paths | 3", "5 | 4 | Order gravel | 1", "6 | 5 | Plant hedge | 4", "7 |  | Days | =SUM(C2:C6) → 11"], []]);
});

test("a new row takes the formulas of its columns but where its line gives one, and the sums take the row in", async () => {
  const r = await kiln((ls) => under(ls, { 2: ["+ | N1 | 5"], 5: ["+ | N2 | 60 | =B4*3"] }));
  expect(r.rows().slice(-2)).toEqual(["7 | N2 | 60 | =B5*3 → 120", "8 | Total | =SUM(B2:B7) → 205 | =SUM(C2:C7) → 410"]);
  expect(r.rows()[3]).toBe("3 | N1 | 5 | → 10");
  expect(r.structure.flatMap((s) => s.widened.map((w) => `${w.at} ${w.to}`))).toEqual(["Kiln!B8 =SUM(B2:B7)", "Kiln!C8 =SUM(C2:C7)"]);
});

test("a new column's formula stands in every row of its list as the save leaves them, the new ones too", async () => {
  const r = await kiln((ls) => [...under(ls, { 1: ["insert 1 row after 1", "2 | N1 | 7"], 5: ["insert 1 row after 5", "6 | N2 | 8"] }), 'insert 1 column after B · header "Threefold" · formula =B2*3']);
  expect(r.rows()).toEqual([
    "1 | Firing | Pots | Threefold | Glaze", "2 | N1 | 7 | → 21 | → 14", "3 | F2 | 20 | → 60 | → 40", "4 | F3 | 30 | → 90 | → 60", "5 | F4 | 40 | → 120 | → 80", "6 | F5 | 50 | → 150 | → 100", "7 | N2 | 8 | → 24 | → 16",
    "8 | Total | =SUM(B2:B7) → 155 |  | =SUM(D2:D7) → 310",
  ].flatMap((l, k) => (k === 1 ? ["C2:C7: =B2*3", "D2:D7: =B2*2", l] : [l])));
  const above = await folderSaved(book([{ name: "Kiln", rows: [["By the bench"], [], [], ["Firing", "Pots"], ["F1", 4], ["F2", 6]] }]), {
    "sheets/Kiln.md": (ls) => [...ls, "insert 1 row after 2", 'insert 1 column after B · header "Twofold" · formula =B5*2'],
  });
  expect(above.rows()).toContain("C6:C7: =B6*2 → 8 | 12");
});

test("a new column's formula reads the new column by its own letter, and the answer gives the line for the one that had it", async () => {
  const till = book([{ name: "Till", rows: [["Day", "In", "Out", "Fee"], ...[2, 3, 4].map((r): Given[] => [`Day ${r - 1}`, r * 10, r * 3, r - 1])] }]);
  const r = await folderSaved(till, { "sheets/Till.md": (ls) => [...ls, 'insert 1 column after C · header "Balance" · formula =N(D1)+B2-C2'] });
  expect(r.rows().slice(1)).toEqual(["D2:D4: =N(D1)+B2-C2", "2 | Day 1 | 20 | 6 | → 14 | 1", "3 | Day 2 | 30 | 9 | → 35 | 2", "4 | Day 3 | 40 | 12 | → 63 | 3"]);
  expect(newColumns({ before: r.before, after: r.model, edits: r.edits, named: (name) => name }).join()).toMatch(/D2: =N\(D1\)\+B2-C2, reads column D in D1 as the new column.*not as column D as laid out \("Fee"\), now column E; for that, write `D2:D4: =N\(E1\)\+B2-C2` once saved/u);
});

test("a row typed with its number right under a list joins all that ends with the list", async () => {
  const crew = book(
    [
      { name: "Crews", rows: [["Crew", "Heads", "Cost"], ...[2, 3, 4, 5].map((r): Given[] => [`T${r}`, r, { f: `B${r}*20`, v: 20 * r }])], table: { name: "Crew", ref: "A1:C5", columns: ["Crew", "Heads", "Cost"] }, after: '<dataValidations count="1"><dataValidation type="whole" sqref="B2:B5"><formula1>1</formula1></dataValidation></dataValidations>' },
      { name: "Sums", rows: [[{ f: "SUM(Crews!$B$2:$B$5)", v: 14 }]] },
    ],
    '<definedName name="Heads">Crews!$B$2:$B$5</definedName>',
  );
  const r = await folderSaved(crew, { "sheets/Crews.md": (ls) => under(ls, { 5: ["6 | T6 | 9"] }) });
  const [s] = r.model.sheets;
  expect([r.rows("Sums"), r.rows().at(-1), r.model.names[0]?.formula, s?.tables.map((t) => t.range.bottom), s?.validations.map((v) => v.at[0]?.bottom)]).toEqual([["A1: =SUM(Crews!$B$2:$B$6) → 23"], "6 | T6 | 9 | → 180", "Crews!$B$2:$B$6", [6], [6]]);
  expect(r.structure.map((x) => [x.what, x.moved])).toEqual([["Crews row 6 joined the list right above, A2:C5", "no row moved"]]);
});

test("a share of the whole list is of the longer list in every row, and a row under part of a list is told", async () => {
  const shares = await folderSaved(book([{ name: "Trees", rows: [["Tree", "Crates", "Share"], ...[4, 5, 6].map((n, k): Given[] => [`Tree ${n}`, n, { f: `B${k + 2}/SUM(B$2:B$4)`, v: n / 15 }])] }]), { "sheets/Trees.md": (ls) => under(ls, { 4: ["5 | Tree 7 | 5"] }) });
  expect(shares.rows()).toEqual(["1 | Tree | Crates | Share", "C2:C5: =B2/SUM(B$2:B$5)", "2 | Tree 4 | 4 | → 0.2", "3 | Tree 5 | 5 | → 0.25", "4 | Tree 6 | 6 | → 0.3", "5 | Tree 7 | 5 | → 0.25"]);
});

const RULE = (at: string, f: string, k: number): string => `<conditionalFormatting sqref="${at}"><cfRule type="expression" dxfId="0" priority="${k}"><formula>${f}</formula></cfRule></conditionalFormatting>`;
const gates = book([{ name: "Gates", rows: [["Gate", "Rungs", "Grade"], ["Wicket", 3, "b"], ["Hurdle", 5, "b"], ["Bridle", 4, "b"]], after: `<autoFilter ref="A1:C4"/>${RULE("A2:C4", "$B2&gt;8", 1)}${RULE("A2:C4", "$B2&lt;4", 2)}${RULE("A2:C4", "$B2=5", 3)}<dataValidations count="1"><dataValidation type="list" sqref="C2:C4"><formula1>"a,b"</formula1></dataValidation></dataValidations>` }]);
/** What is on the first sheet beside its cells. */
const beside = ({ model: { sheets: [s] } }: FolderSaved): unknown => ({
  filter: s?.autoFilter && formatA1(s.autoFilter, null),
  rules: s?.conditional.flatMap((c) => c.rules.map((x) => `${c.at.map((a) => formatA1(a, null)).join(" ")} ${x.formulas.join()}`)),
  lists: s?.validations.flatMap((v) => v.at.map((a) => formatA1(a, null))),
});

test("ranges written to the last row that the save makes end there, and a rule taken out or made narrower is that one of several on one range", async () => {
  const rows = { 4: ["+ | Plank | 1 | a", "+ | Stile | 6 | a"] };
  const r = await folderSaved(gates, {
    "sheets/Gates.md": (ls) => under(ls, rows).map((l) => l.replace("filter buttons on A1:C4", "filter buttons on A1:C6")),
    "format.md": (ls) => ls.filter((l) => !/^conditional.*\$B2>8/u.test(l)).map((l) => l.replace(/^conditional A2:C4(: .*\$B2<4)$/u, "conditional A2:B6$1").replace(/^validation C2:C4: /u, "validation C2:C6: ")),
  });
  expect([beside(r), r.not]).toEqual([{ filter: "A1:C6", rules: ["A2:B6 $B2<4", "A2:C6 $B2=5"], lists: ["C2:C6"] }, []]);
  const wider = await folderSaved(gates, { "sheets/Gates.md": (ls) => under(ls, rows).map((l) => l.replace("1 | Gate | Rungs | Grade", '1 | Gate | Rungs | Grade | Key\nD2:D6: =A2&"_"&B2').replace("filter buttons on A1:C4", "filter buttons on A1:D6")) });
  expect([wider.rows()[1], beside(wider), wider.not]).toMatchObject(['D2:D6: =A2&"_"&B2', { filter: "A1:D6" }, []]);
});

test("a rule's line stands among the others by its place, and its test stays each cell's own where it begins further left", async () => {
  const more = await folderSaved(gates, { "format.md": (ls) => ls.flatMap((l) => (l.includes("$B2=5") ? ["conditional B2:B4: bold when value > 1", l] : [l])) });
  expect(more.text("format.md").split("\n").filter((l) => l.startsWith("conditional")).map((l) => l.replace(/^conditional (\S+): .*when /u, "$1 "))).toEqual(["A2:C4 $B2>8", "A2:C4 $B2<4", "B2:B4 value > 1", "A2:C4 $B2=5"]);
  const larder = book([{ name: "Larder", rows: [["Crock", "Held", "Wanted", "Order"], ["Cruet", 7, 9, 2]], after: RULE("D2:D5", "D2&gt;0", 1) }]);
  expect(beside(await folderSaved(larder, { "format.md": (ls) => ls.map((l) => l.replace("conditional D2:D5", "conditional D2:D5, A2:C5")) }))).toMatchObject({ rules: ["A2:C5 D2:D5 A2>0"] });
  const dates = book([{ name: "Kilns", rows: [["Kiln", "Heat"], ["Tall", 940], ["Squat", 1180], ["Raku", 700]], after: RULE("B2:B4", "B2&lt;1000", 1) }]);
  expect(beside(await folderSaved(dates, { "format.md": (ls) => ls.flatMap((l) => (l.startsWith("conditional B2:B4") ? [l, l.replace("B2:B4", "A2:A4")] : [l])) }))).toMatchObject({ rules: ["B2:B4 B2<1000", "A2:A4 B2<1000"] });
});

test("a look down to the last row that the save makes ends there, above the total, also from a row that another new one moves", async () => {
  const looks = async (range: string, ...after: number[]): Promise<unknown> => {
    const r = await folderSaved(KIT, { "sheets/Kit.md": (ls) => under(ls, Object.fromEntries(after.map((n) => [n, ["+ | Froe | 1"]]))), "format.md": (ls) => [...ls, "", "## Kit", `${range}: bold`] });
    return [r.not, r.text("format.md").split("\n").filter((l) => l.endsWith("bold"))];
  };
  expect(await looks("B2:B8", 2)).toEqual([[], ["B2:B8: bold"]]);
  expect(await looks("B4:B8", 2, 4)).toEqual([[], ["B5:B9: bold"]]);
});

test("a column put in beside coloured names takes their colour only where it says one of them", async () => {
  const boats = book([{ name: "Boats", rows: [["Boat", "Place", "Length"], ...([["Tern", "Jetty"], ["Plover", "Pontoon"], ["Dunlin", "Jetty"], ["Knot", "Pontoon"]] as const).map(([b, p]): Given[] => [b, { v: p, s: p === "Jetty" ? BLUE : PINK }, "nine"])] }]);
  const r = await folderSaved(boats, { "sheets/Boats.md": (ls) => [...ls, "insert 1 column after B", ...["Berth", "West", "East", "Pontoon", "North"].map((t, k) => `C${k + 1}: ${t}`)] });
  const [s] = r.model.sheets;
  expect([2, 3, 4, 5].map((row) => [2, 3, 4].map((col) => r.model.styles.classOf(s?.cells.get(row, col)?.xf ?? (0 as never))?.fill ?? "none").join(" "))).toEqual(["9FC5E8 none none", "D5A6BD none none", "9FC5E8 D5A6BD none", "D5A6BD none none"]);
});

test("cells are merged by the ranges that the sheet's line has, and parted where it has them no more", async () => {
  const fields = (await folderSaved(book([{ name: "Barley", rows: [["Barley by field"], [], ["Field", "Sown", "Bushels"], ["Upper", 4, 120]] }]), { "sheets/Barley.md": (ls) => [...ls, "merge A1:C1, A7:C8"] })).file;
  const merged = async (to: string): Promise<unknown> => (await folderSaved(fields, { "sheets/Barley.md": (ls) => ls.map((l) => l.replace("# merged: A1:C1, A7:C8", to)) })).model.sheets[0]?.merges.map((a) => formatA1(a, null));
  expect([await merged("# merged: A1:C1, A9:B9"), await merged("")]).toEqual([["A1:C1", "A9:B9"], []]);
});

test("two headings of a table trade their names, and a formula of the same save reads them as they are then", async () => {
  const stays = book([{ name: "Kennel", rows: [["Dog", "Nights", "Rate"], ["Rolo", 2, 30], ["Fudge", 3, 35], ["Biscuit", 4, 40], ["Pickle", 5, 45]], table: { name: "Stays", ref: "A1:C5", columns: ["Dog", "Nights", "Rate"] } }, { name: "Sums", rows: [[{ f: "SUM(Stays[Rate])", v: 150 }]] }]);
  const r = await folderSaved(stays, { "sheets/Kennel.md": (ls) => ls.map((l) => l.replace("Nights | Rate", "Rate | Nights")), "sheets/Sums.md": (ls) => [...ls, "A2: =MAX(Stays[Rate])"] });
  expect([r.model.sheets[0]?.tables[0]?.columns.map((c) => c.name), r.rows("Sums")]).toEqual([["Dog", "Rate", "Nights"], ["A1: =SUM(Stays[Nights]) → 150", "A2: =MAX(Stays[Rate]) → 5"]]);
});

const LOOMS = [2, 3, 4, 5, 6, 7, 8, 9].map((r): Given[] => [`Loom ${r}`, `Weaver ${r}`, r * 3]);
const TITLE = ["insert 2 rows after 0", "A1: Looms at work"];
test.for<readonly [string, readonly string[], string]>([
  ["prints only A1:C9", ["insert 2 rows after 4"], "prints only A1:C11"],
  ["prints only A1:C11", ["insert 2 rows after 4"], "prints only A1:C11"],
  ["prints only A1:C9", ['insert 1 column after B · header "Yarn"'], "prints only A1:D9"],
  ["prints only A1:D9", ['insert 1 column after B · header "Yarn"'], "prints only A1:D9"],
  ["prints only A1:C9", ["insert 1 row after 9", "A10: Loom 10"], "prints only A1:C10"],
  ["prints only A1:C10", ["insert 1 row after 9", "A10: Loom 10"], "prints only A1:C10"],
  ["prints only A1:C9", ["delete row 4"], "prints only A1:C8"],
  ["prints only A1:C8", ["delete row 4"], "prints only A1:C8"],
  ["prints only A1:C9", TITLE, "prints only A1:C11"],
  ["prints row 1 atop each page", TITLE, "prints row 3 atop each page"],
  ["prints row 3 atop each page", TITLE, "prints row 3 atop each page"],
  ["frozen at B2", TITLE, "frozen at B4"],
  ["frozen at A4", TITLE, "frozen at A4"],
  ["frozen at A2", ["insert 2 rows after 4"], "frozen at A2"],
])("a sheet's line in book.md names rows and columns as laid out or as the save leaves them: %s beside %s", async ([words, lines, want]) => {
  const r = await folderSaved(book([{ name: "Looms", rows: [["Loom", "Weaver", "Ells"], ...LOOMS] }]), { "book.md": (ls) => ls.map((l) => (l.startsWith("1. Looms") ? `${l} · ${words}` : l)), "sheets/Looms.md": (ls) => [...ls, ...lines] });
  expect([r.not, r.text("book.md")]).toEqual([[], expect.stringContaining(want)]);
});

test("a header that the save puts in over a list that has none is frozen and repeated by its row", async () => {
  const r = await folderSaved(book([{ name: "Looms", rows: [[], ...LOOMS] }]), {
    "book.md": (ls) => ls.map((l) => (l.startsWith("1. Looms") ? `${l} · frozen at A3 · prints row 2 atop each page` : l)),
    "sheets/Looms.md": (ls) => [...ls, "insert 1 row after 1", "A2: Loom", "B2: Weaver", "C2: Ells"],
  });
  expect(r.text("book.md")).toContain("frozen at A3 · prints row 2 atop each page");
});

test("a formula's range that ends past the rows as laid out takes the new rows in, and what it reads is read by their numbers", async () => {
  const doubles = book([{ name: "Crew", rows: [["Item", "Count", "Double"], ...["Pike", "Carp", "Perch", "Ling"].map((n, k): Given[] => [n, k + 1, { f: `B${k + 2}*2`, v: 2 * k + 2 }]), [], ["Counted at dawn."]] }]);
  const both = await folderSaved(doubles, { "sheets/Crew.md": (ls) => under(ls, { 3: ["+ | Bream | 5"], 5: ["6 | Ruffe | 6"] }).map((l) => l.replace("C2:C5: =B2*2", "C2:C6: =B2*2")) });
  expect(both.rows()).toEqual(["1 | Item | Count | Double", "C2:C7: =B2*2", "2 | Pike | 1 | → 2", "3 | Carp | 2 | → 4", "4 | Bream | 5 | → 10", "5 | Perch | 3 | → 6", "6 | Ling | 4 | → 8", "7 | Ruffe | 6 | → 12", "A8: Counted at dawn."]);
  const shares = book([{ name: "Crew", rows: [["Client", "Net", "Share"], ...["Pike", "Carp", "Perch"].map((n, k): Given[] => [n, 10 * k + 10, { f: `B${k + 2}/$B$5`, v: (k + 1) / 6 }]), ["Total", { f: "SUM(B2:B4)", v: 60 }]] }]);
  const one = await folderSaved(shares, { "sheets/Crew.md": (ls) => under(ls, { 1: ["insert 1 row before 4"] }).map((l) => l.replace("C2:C4: =B2/$B$5", "C2:C5: =B2/$B$6")) });
  expect([one.not, one.rows()]).toEqual([[], expect.arrayContaining(["C2:C5: =B2/$B$6"])]);
});

test("a link put on a cell is blue and underlined but where the cell has a colour of its own, and goes with its row", async () => {
  const slips = book([{ name: "Slips", rows: [["Slip", "Site", "Ells"], ["North", "none", 12], ["South", { v: "none", s: BLUE }, 9], ["East", "none", 7], ["West", "none", 6]] }, { name: "Oars", rows: [["Oar"], ["Ash"]] }]);
  const r = await folderSaved(slips, {
    "sheets/Slips.md": (ls) => under(ls, { 5: ["+ | [Mizzen](www.mizzen.example) | none | [4](tel:+15550100)"], 2: ["  link on A2: #Oars!A2", "  link on B2: https://west.example"], 3: ["  link on B3: https://east.example"] }),
    "format.md": (ls) => [...ls, "", "## Slips", "B2: color 7A1F1F"],
  });
  const looks = [2, 3, 6].map((row) => [1, 2, 3].map((col) => { const f = r.model.styles.classOf(r.model.sheets[0]?.cells.get(row, col)?.xf ?? (0 as never))?.font; return `${f?.color ?? "own"}${f?.underline == null ? "" : " underlined"}`; }).join(", "));
  expect([r.not, r.rows()[5], looks]).toEqual([[], "6 | Mizzen | none | 4", ["0563C1 underlined, 7A1F1F underlined, own", "own, own underlined, own", "0563C1 underlined, own, 0563C1 underlined"]]);
});

test("a header and a formula for a new column go to the first of two lists, and the answer has the lines for the other", async () => {
  const list = (from: number, name: string): Given[][] => [[name, "In", "Out", "Net"], ...[1, 2, 3].map((k): Given[] => [`${name} ${k}`, k * 10, k * 3, { f: `B${from + k}-C${from + k}`, v: k * 7 }])];
  const till = book([{ name: "Till", rows: [...list(1, "Day"), [], [], ...list(7, "Night")] }]);
  const told = async (line: string): Promise<string> => {
    const r = await folderSaved(till, { "sheets/Till.md": (ls) => [...ls, line] });
    return newColumns({ before: r.before, after: r.model, edits: r.edits, named: (name) => name }).join(" ");
  };
  expect(await told('insert 1 column after B · header "Twice" · formula =B2*2')).toContain("went to the table in A1:E4 alone, and C7:C10 of the table in A7:E10 is empty: for them there too, write `C7: Twice` and `C8:C10: =B8*2`");
  expect(await told('insert 1 column after B · header "Twice" · formula =B8*2')).toContain("went to the table in A7:E10 alone, and C1:C4 of the table in A1:E4 is empty: for them there too, write `C1: Twice` and `C2:C4: =B2*2`");
  expect(await told('insert 1 column after D · header "Twice" · formula =B2*2')).toContain("and E7:E10 beside the table in A7:D10 is empty: for them there too, write `E7: Twice` and `E8:E10: =B8*2`");
});

test("a formula shows its value as the cells it reads are shown, where all of them are shown so", async () => {
  const r = await folderSaved(book([{ name: "Stone", rows: [["Quoin"]] }]), {
    "sheets/Stone.md": () => ["A1: 5%", "A2: 7%", "A3: =AVERAGE(A1:A2)", "B1: =A1+A2", "C1: =1+A1", "D1: =200*A1", "E1: £40", "F1: =E1*(1+A1)", "G1: 2031-01-06", "G2: 2031-02-10", "G3: =G2-G1", "G4: =G2+7", "G5: =MAX(G1:G2)", "G6: =DATE(2031,3,4)"],
  });
  expect(r.rows().flatMap((l) => (l.includes("→") ? [l.replace(/ .* → /u, " ")] : []))).toEqual(["B1: 12%", "C1: 1.05", "D1: 10", "F1: £42", "A3: 6%", "G3: 35", "G4: 2031-02-17", "G5: 2031-02-10", "G6: 2031-03-04"]);
});

test("the filter buttons of a list grow with its rows by their line, with the columns filtered, the order and the hidden name", async () => {
  const filter = '<autoFilter ref="A1:C6"><filterColumn colId="0"><filters><filter val="Round 4"/></filters></filterColumn><filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="10"/></customFilters></filterColumn><sortState ref="A2:C6"><sortCondition ref="C2:C6"/></sortState></autoFilter>';
  const results = book([{ name: "Results", rows: [["Round", "Team", "Points"], ...[2, 3, 4, 5, 6].map((r): Given[] => [`Round ${r}`, `Team ${r}`, r * 4])], after: filter }], '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">Results!$A$1:$C$6</definedName>');
  const xmlOf = async (edit: (ls: string[]) => string[]): Promise<unknown> => {
    const parts = partsOf((await folderSaved(results, { "sheets/Results.md": edit })).file);
    return [parts.get("/xl/worksheets/sheet1.xml")?.match(/(?<=<(?:autoFilter|sortState|sortCondition) ref=")[^"]*|(?<=colId=")\d+/gu), /(?<=_FilterDatabase"[^>]*>)[^<]*/u.exec(parts.get("/xl/workbook.xml") ?? "")?.[0]];
  };
  expect(await xmlOf((ls) => under(ls, { 6: ["7 | Round 7 | Team 7 | 28", "8 | Round 8 | Team 8 | 32"] }).map((l) => l.replace("filter buttons on A1:C6", "filter buttons on A1:C8")))).toEqual([["A1:C8", "0", "2", "A2:C8", "C2:C8"], "Results!$A$1:$C$8"]);
  expect(await xmlOf((ls) => ls.map((l) => l.replace("filter buttons on A1:C6", "filter buttons on B1:C6")))).toEqual([["B1:C6", "1", "B2:C6", "C2:C6"], "Results!$B$1:$C$6"]);
});

test("a line that cannot be written is refused with why, and the others are written with their cells as they are then", async () => {
  const cones = book([{ name: "Cones", rows: [["Cone", "Glaze", "Weight"], ["Alder", 3, 4], ["Birch", 5, 6], ["Hazel", 7, 8], ["Rowan", 9, 1]], table: { name: "Cones", ref: "A1:C5", columns: ["Cone", "Glaze", "Weight"] } }]);
  const r = await folderSaved(cones, { "sheets/Cones.md": (ls) => [...under(ls, { 2: ["+ | Cedar | 7 | =C4*2"] }), "insert 2000000 rows after 5", "F1: =Cones[@Weight]", "G4:G6: =Cones[@Weight]", "H4:H5: =Cones[@Weight]", 'F2: =XMATCH("Alder",A2:B3)', "J1: =SUM(Cones[Tint])", "K1: =SUM(cones[WEIGHT])"] });
  expect(r.rows()).toEqual(["1 | Cone | Glaze | Weight |  |  |  |  |  |  |  | =SUM(Cones[Weight]) → 35", "G5:G6: =Cones[[#This Row],[Weight]]", "H5:H6: =Cones[[#This Row],[Weight]]", "2 | Alder | 3 | 4", "3 | Cedar | 7 | =C5*2 → 16", "4 | Birch | 5 | 6", "5 | Hazel | 7 | 8 |  |  |  | → 8 | → 8", "6 | Rowan | 9 | 1 |  |  |  | → 1 | → 1"]);
  expect(r.not.map((n) => /"(?:problem|key)":"[^"]*"/u.exec(n)?.[0])).toEqual(['"problem":"row_the_table_has_not"', '"problem":"lookup_ranges_differ"', '"key":"Cones[Tint]"', '"problem":"2000000 rows in one insert"', '"problem":"2000000 rows in one insert"']);
});

const TILL = book([{ name: "Till", rows: [["Day", "In", "Out"], ...[2, 3, 4, 5].map((r): Given[] => [`Day ${r - 1}`, r * 10, r * 3])] }]);
const TOP = ["insert 1 row after 1", "A2: Day 0", "B2: 5", "C2: 1"];
test.for<readonly [string, readonly string[], readonly string[]]>([
  ["=N(D1)+B2-C2", TOP, ["D2:D6: =N(D1)+B2-C2", "4", "18", "39", "67", "102"]],
  ["=B2-N(B1)", TOP, ["D2:D6: =B2-N(B1)", "5", "15", "10", "10", "10"]],
  ["=B2/B$2", TOP, ["D2:D6: =B2/B$3", "0.25", "1", "1.5", "2", "2.5"]],
  ["=N(D1)+B2-C2", ["delete row 2"], ["D2:D4: =N(D1)+B2-C2", "21", "49", "84"]],
])("a new column's formula reads the row above on every row, and the row it names: %s beside %s", async ([f, lines, want]) => {
  const r = await folderSaved(TILL, { "sheets/Till.md": (ls) => [...ls, `insert 1 column after C · header "New" · formula ${f}`, ...lines] });
  expect([r.not, r.rows().slice(1).map((l) => l.replace(/^\d+ \|.*→ /u, ""))]).toEqual([[], want]);
});

test("a range down a new column fills the new rows among its own, and none under it", async () => {
  const twice = async (after: number, range: string): Promise<unknown> =>
    (await folderSaved(TILL, { "sheets/Till.md": (ls) => [...under(ls, { [after]: ["+ | New | 8 | 2"] }), 'insert 1 column after C · header "Twice"', `${range}: =C2*2`] })).rows().filter((l) => /^D|New/u.test(l));
  expect([await twice(3, "D2:D5"), await twice(3, "D2:D6"), await twice(5, "D2:D5")]).toEqual([["D2:D6: =C2*2", "4 | New | 8 | 2 | → 4"], ["D2:D6: =C2*2", "4 | New | 8 | 2 | → 4"], ["D2:D5: =C2*2", "6 | New | 8 | 2"]]);
});

test("a row put in beside rows that go takes the formula of the rows it was put between", async () => {
  const spars = [["strop", 9.25, 2], ["sprit", 8.74, 3], ["boom", 5, 1], ["gaff", 7, 2], ["jib", 6, 4]] as const;
  const file = (f: (r: number) => string): Uint8Array =>
    book([{ name: "Spars", rows: [["Spar", "Lashed", "Stowed", "Slack"], ...spars.map(([n, a, b], k): Given[] => [n, a, b, k === 2 ? "heel" : k < 2 ? { f: f(k + 2), v: Math.round((a - b) * 10) / 10 } : { f: `B${k + 2}-C${k + 2}`, v: a - b }])] }]);
  const slack = async (of: Uint8Array, gone: number, edit = (l: string): string => l): Promise<unknown> => {
    const r = await folderSaved(of, { "sheets/Spars.md": (ls) => [...under(ls, { 2: ["insert 1 row after 2", "A3: bowsprit", "B3: 3.27", "C3: 1"] }).map(edit), `delete row ${gone}`] });
    return [r.not, r.rows().filter((l) => /^D|bowsprit/u.test(l))];
  };
  const between = await folderSaved(file((r) => `ROUND(B${r}-C${r},1)`), { "sheets/Spars.md": (ls) => under(ls, { 2: ["+ | bowsprit | 3 | 1"], 4: ["+ | luff | 4 | 1"] }) });
  expect(between.structure.flatMap((x) => x.facts)).toEqual(["classes from row 4", "Spars!D6 left empty, as D5 holds a value and D7 a formula", "classes from row 2", "Spars!D3 takes the formula of D2 and D4"]);
  const rounded = file((r) => `ROUND(B${r}-C${r},1)`);
  expect(await slack(rounded, 2)).toEqual([[], ["D2:D3: =ROUND(B2-C2,1)", "D5:D6: =B5-C5", "2 | bowsprit | 3.27 | 1 | → 2.3"]]);
  expect(await slack(rounded, 3)).toEqual([[], ["D2:D3: =ROUND(B2-C2,1)", "D5:D6: =B5-C5", "3 | bowsprit | 3.27 | 1 | → 2.3"]]);
  expect(await slack(file((r) => `B${r}-C${r}`), 2, (l) => l.replace("D2:D3: =B2-C2", "D2:D3: =ROUND(B2-C2,1)"))).toEqual([[], ["D2:D3: =ROUND(B2-C2,1)", "D5:D6: =B5-C5", "2 | bowsprit | 3.27 | 1 | → 2.3"]]);
});

const HIVES = book([{ name: "Hives", rows: [["Hive", "Keeper", "Honey"], ...["Ann", "Bo", "Cy", "Dov", "Eli"].map((n, k): Given[] => [`H${k + 1}`, n, 10 * k + 10]), [], ["Total", null, { f: "SUM(C2:C6)", v: 150 }]] }]);
test("a new row goes in beside one that cannot, and without its value in a column that goes", async () => {
  const saved = async (put: Readonly<Record<string, readonly string[]>>, ...end: string[]): Promise<unknown> => {
    const r = await folderSaved(HIVES, { "sheets/Hives.md": (ls) => [...under(ls, put), ...end] });
    return [r.rows().slice(4, 7), r.not.length];
  };
  const one = ["5 | H7 | Gus | =C7*2 → 100", "6 | H4 | Dov | 40", "7 | H5 | Eli | 50"];
  expect(await saved({ 2: ["+ | H6 | Fay | =NECTAR(2)"], 4: ["+ | H7 | Gus | =C6*2"] })).toEqual([one, 1]);
  expect(await saved({ 4: ["+ | H7 | Gus | =C6*2"] }, "insert 2000000 rows after 2", "A3: H6")).toEqual([one, 2]);
  expect(await saved({ 4: ["+ | H6 | Fay | 6"] }, "delete column B")).toEqual([["5 | H6 | 6", "6 | H4 | 40", "7 | H5 | 50"], 1]);
});

test("a look's line names a new row as its cells do, beside a row that goes and one put in above", async () => {
  const bold = async (put: Readonly<Record<string, readonly string[]>>, ...gone: number[]): Promise<unknown> =>
    (await folderSaved(HIVES, { "sheets/Hives.md": (ls) => without(under(ls, put), ...gone), "format.md": (ls) => [...ls, "", "## Hives", "A5:C5: bold"] })).text("format.md").match(/^.*: bold$/gmu);
  const own = ["insert 1 row after 4", "A5: H6", "C5: 2"];
  expect([await bold({ 4: own }), await bold({ 4: own }, 2), await bold({ 1: ["insert 1 row after 1", "A2: H0"], 4: own })]).toEqual([["A5:C5: bold"], ["A4:C4: bold"], ["A6:C6: bold"]]);
});

test("columns typed right beside a list take its look, and their formulas the format of what they read", async () => {
  const apples = book([{ name: "Apples", rows: [["Apple", "Price", "Baskets"].map((v) => ({ v, s: BOLD })), ...[["Cox", 5, 3], ["Gala", 4, 6], ["Fuji", 2, 7]].map(([n = "", p = 0, b = 0]): Given[] => [n, { v: p, s: MONEY }, { v: b, s: BLUE }])] }]);
  const r = await folderSaved(apples, { "sheets/Apples.md": (ls) => [...ls, "D1: Takings", "D2:D4: =B2*C2", "E1: Half", "E2:E4: =D2/2"] });
  expect(r.text("format.md").match(/^[A-Z]\d.*$/gmu)).toEqual(["A1:E1: bold", "B2:B4: number #,##0.00", "C2:C4: fill 9FC5E8", "D2:E4: number #,##0.00 · fill 9FC5E8"]);
  expect(r.notes).toEqual([{ note: "look_beside", at: "Apples!D1:E4", like: "C1:C4" }]);
});

test("a chart of a list's columns draws no point for their headings, and a table goes over a part of a filter that goes", async () => {
  const rounds = book([{ name: "Rounds", rows: [["Round", "Team", "Points"], ["R1", "Rooks", 4], ["R2", "Jays", 9], ["R3", "Wrens", 2]], after: '<autoFilter ref="B1:C4"/>' }]);
  const r = await folderSaved(rounds, { "sheets/Rounds.md": (ls) => ls.filter((l) => !l.startsWith("# filter")), "format.md": (ls) => [...ls, "", "## Rounds", "A1:B4: table Scores"], "charts.md": (ls) => [...ls, "## Rounds", 'chart: column "Points" · categories B1:B4 · series C1:C4', 'chart: column "All" · categories B:B · series C:C', 'chart: column "Some" · categories B2:B3 · series C:C'] });
  expect([r.not, r.model.sheets[0]?.tables.map((t) => formatA1(t.range, null)), r.text("charts.md").match(/^chart.*$/gmu)]).toEqual([
    [],
    ["A1:B4"],
    ([["Points", 4], ["All", 4], ["Some", 3]] as const).map(([t, last], k) => `chart ${k + 1}: column "${t}" · at A6:H20 · categories Rounds!B2:B${last} · series Rounds!C2:C${last} named Rounds!C1`),
  ]);
});

test("the formulas of a run of new rows read its rows by their place among its lines, one left out", async () => {
  const r = await folderSaved(HIVES, { "sheets/Hives.md": (ls) => under(ls, { 4: ["+ | H6 | Fay | 6", "+ | H7 | Gus | 7 | 8 | 9 | 10", "+ | H8 | Hal | =C5*2", "+ | H9 | Ivy | =C7*3", "+ | H10 | Jo | =C6*2"] }) });
  expect(r.rows().slice(4, 9)).toEqual(["5 | H6 | Fay | 6", "6 | H8 | Hal | =C5*2 → 12", "7 | H9 | Ivy | =C6*3 → 36", "8 | H10 | Jo", "9 | H4 | Dov | 40"]);
  expect(r.not).toEqual([expect.stringContaining("it has 6 cells"), expect.stringContaining("C6 in =C6*2 names new row 6, whose line this save does not write")]);
});

test("a sheet that the save renames takes its lines, and formulas read its new row by either name", async () => {
  const piers = book([{ name: "Lanterns", rows: [["Pier", "Lit"], ["Heron", 4], ["Osprey", 6], ["Plover", 9]] }, { name: "Tally", rows: [["All", { f: "SUM(Lanterns!B2:B4)", v: 19 }]] }]);
  const r = await folderSaved(piers, {
    "book.md": (ls) => ls.map((l) => l.replace("1. Lanterns", "1. Beacons")),
    "sheets/Lanterns.md": (ls) => [...ls, "insert 1 row after 3", "A4: Curlew", "B4: 5"],
    "sheets/Tally.md": (ls) => [...ls, "B2: =Beacons!B4*10", "B3: =Lanterns!B4*100"],
  });
  expect([r.not, r.rows().slice(3), r.rows("Tally")]).toEqual([[], ["4 | Curlew | 5", "5 | Plover | 9"], ["A1: All", "B1: =SUM(Beacons!B2:B5) → 24", "B2: =Beacons!B5*10 → 90", "B3: =Beacons!B5*100 → 900"]]);
});

test("two lines for one cell whose words do not tell which row each means are not written, and no row loses what it holds", async () => {
  const tilth = book([{ name: "Tilth", rows: [["Yard chores"], [], [], [], ["1", "Dig beds", 2], ["2", "Lay paths", 3], ["3", "Plant hedge", 4]] }]);
  const r = await folderSaved(tilth, { "sheets/Tilth.md": (ls) => ls.flatMap((l) => (l === "A6: '2" ? ["insert 1 row after 5", "A6: x", "B6: Buy tools", "C6: 1", "A7: '3", "B7: Lay stone paths", "C7: 5"] : /^[BC]6: /u.test(l) ? [] : [l])) });
  expect(r.rows().slice(1)).toEqual(["A5: '1", "B5: Dig beds", "C5: 2", "A6: x", "B6: Buy tools", "C6: 1", "A7: '2", "B7: Lay paths", "C7: 3", "A8: '3", "B8: Plant hedge", "C8: 4"]);
  expect(r.not).toEqual([expect.stringMatching(/row 7 is named twice.*row 6, which no line names, keeps what it holds.*`A7: '3`.* for the row that was 6, or `A8: '3`.* for the row that was 7/u)]);
});

test("a look's line down a column yet empty ends on the last row that the save makes", async () => {
  const r = await folderSaved(HIVES, { "sheets/Hives.md": (ls) => under(ls, { 3: ["+ | H6 | Fay | 6"] }), "format.md": (ls) => [...ls, "", "## Hives", "D2:D6: number 0.0"] });
  expect(r.text("format.md").match(/^[A-Z]\d.*$/gmu)).toEqual(["D2:D7: number 0.0"]);
});

test("a look's line over most of a list leaves the new rows outside it plain", async () => {
  const cot = book([{ name: "Cot", rows: [["Perch", "Squabs", "Clutch"], ...["Tumbler", "Pouter", "Fantail", "Jacobin", "Owlet"].map((p, k): Given[] => [p, k + 1, { f: `B${k + 2}*2`, v: 2 * k + 2 }]), ["Tally", { f: "SUM(B2:B6)", v: 15 }]] }]);
  const r = await folderSaved(cot, { "sheets/Cot.md": (ls) => under(ls, { 1: ["+ | Runt | 1"], 3: ["+ | Racer | 2"], 6: ["+ | Homer | 3"] }), "format.md": (ls) => [...ls, "", "## Cot", "A3:C5: italic"] });
  expect(r.text("format.md").match(/^[A-Z]\d.*$/gmu)).toEqual(["A4:C7: italic"]);
});

test("columns typed right beside a table are its columns, with formulas by its names", async () => {
  const spools = book([{ name: "Spools", rows: [["Skein", "Reels", "Twist"], ["Red", 2, 2], ["Blue", 7, 2], ["Teal", 3, 2]], table: { name: "Spools", ref: "A1:C4", columns: ["Skein", "Reels", "Twist"] } }]);
  const r = await folderSaved(spools, { "sheets/Spools.md": (ls) => [...ls, "D1: Turns", "D2:D4: =[@Reels]*[@Twist]", "E1: Doubled", "E2:E4: =[@Turns]*2"] });
  expect([r.not, r.model.sheets[0]?.tables.map((t) => t.columns.map((c) => c.name).join()), r.rows().at(-1)]).toEqual([[], ["Skein,Reels,Twist,Turns,Doubled"], "4 | Teal | 3 | 2 | → 6 | → 12"]);
  expect(partsOf(r.file).get("/xl/tables/table1.xml")?.match(/<calculatedColumnFormula[^<]*/gu)).toEqual(["<calculatedColumnFormula>Spools[[#This Row],[Reels]]*Spools[[#This Row],[Twist]]", "<calculatedColumnFormula>Spools[[#This Row],[Turns]]*2"]);
});

test("a row typed by hand over a total or among the rows, those below numbered on, is read as put in there, and one left out as taken out", () => {
  const laid = sheetLaidOut(KIT, "sheets/Kit.md");
  const lines = (laid?.text ?? "").trimEnd().split("\n");
  const read = (edit: (l: string, row: number) => string[], ...end: string[]): unknown => {
    const by = withRowsPutIn([...lines.flatMap((l) => edit(l, Number(/^\d+(?= \|)/u.exec(l)?.[0] ?? 0))), ...end].join("\n"), laid, "Kit", []);
    return by?.text.split("\n").filter((l) => !lines.includes(l)) ?? null;
  };
  const from = (first: number, by: number) => (l: string, row: number): string => (row < first ? l : l.replace(/^\d+/u, String(row + by)));
  expect(read((l, row) => [...(row === 8 ? ["8 | Adze | 3"] : []), from(8, 1)(l, row)])).toEqual(["+ | Adze | 3"]);
  expect(read((l, row) => [...(row === 4 ? ["4 | Adze | 3", "5 | Froe | 6"] : []), from(4, 2)(l, row)], "A12: In May")).toEqual(["+ | Adze | 3", "+ | Froe | 6", "A10: In May"]);
  expect(read((l, row) => (row === 4 ? [] : [from(5, -1)(l, row)]))).toEqual([]);
  expect(read((l, row) => [row === 3 ? "3 | Froe | 6" : l], "9 | More | 1")).toBeNull();
});
