// What the drafts of several people hold and the file they were joined into lacks: a change that one of them made alone.
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { basename, join } from "node:path";
import { afterEach, beforeEach, describe, expect, it } from "vitest";
import { droppedChanges } from "./check/dropped-changes.ts";
import { bytesOf } from "./check/kinds.ts";
import { bookFile } from "./testing/books.ts";
import { table } from "./testing/clauses.ts";
import { removeCopies } from "./testing/files.ts";
import { boxOf, smallDeck, titleOf } from "./testing/small-deck.ts";
import { para } from "./testing/toc.ts";
import { wordFile } from "./testing/word.ts";

let root = "";
beforeEach(() => {
  root = mkdtempSync(join(tmpdir(), "ao-dropped-"));
});
afterEach(() => {
  rmSync(root, { recursive: true, force: true });
  removeCopies();
});

const RULES = [
  "The orchard is let by the season to one grower.",
  "The grower keeps the ditches clear and the hedges cut.",
  "Bees may stand along the south hedge from April to August.",
  "The gate is locked at dusk, and the key hangs in the porch of the mill.",
  "Dogs stay on the lead.",
  "Fires are lit only in the ring by the pond.",
  "The rent is due on the first of June.",
  "Ladders are kept in the long shed and are lent for a day.",
  "Windfalls belong to whoever picks them up.",
  "Write to the keeper by the end of each month.",
];
type Texts = readonly string[];
const word = (texts: Texts): Uint8Array => bytesOf(wordFile("Rules.docx", texts.map((t) => para(t)).join("")));
/** Two rules a slide, each in a box of its own; `notes`: by the slide's number from 0. */
const noted = (texts: Texts, notes: Readonly<Record<number, Texts>>): Uint8Array =>
  smallDeck("Rules", Array.from({ length: Math.ceil(texts.length / 2) }, (_, k) => ({
    layout: "Title Only" as const,
    pieces: [titleOf(`Rules, part ${k + 1}`), ...texts.slice(k * 2, k * 2 + 2).map((t, i) => boxOf(`Rule ${i + 1}`, 2 + 2 * i, t))],
    ...(notes[k] === undefined ? {} : { notes: [...notes[k]] }),
  })));
const deck = (texts: Texts): Uint8Array => noted(texts, {});

/** The rules with each of these put in the place of the one it names by its number, or after it. */
const drafted = (texts: Texts, instead: Readonly<Record<number, string>>, after: Readonly<Record<number, string>> = {}): Texts =>
  texts.flatMap((t, i) => [instead[i] ?? t, ...(after[i] === undefined ? [] : [after[i]])]);

const MAY = { 2: "Bees may stand along the south hedge from March to August.", 4: "Dogs stay on the lead, also in the lane.", 6: "The rent is due on the tenth of June.", 7: "Ladders are kept in the long shed and are lent for a week." };
const JUNE = { 1: "The grower keeps the ditches clear, the hedges cut and the paths mown.", 8: "Windfalls go to the school.", 6: "The rent is due on the last of June." };
const [mays, junes] = [drafted(RULES, MAY), drafted(RULES, JUNE)];
const both = { ...MAY, ...JUNE };

/** What is said of the file with the texts `joined`, where the files `given` lay there. */
function dropped(joined: Texts, given: Readonly<Record<string, Texts>>): string[];
function dropped<T>(joined: T, given: Readonly<Record<string, T>>, of: (texts: T) => Uint8Array, ext: string): string[];
function dropped(joined: Texts, given: Readonly<Record<string, Texts>>, of: (texts: Texts) => Uint8Array = word, ext = "docx"): string[] {
  const put = (name: string, texts: Texts): string => {
    const at = join(root, `${name}.${ext}`);
    writeFileSync(at, of(texts));
    return at;
  };
  const kept = new Map(Object.entries(given).map(([name, texts]) => [join("/lent", `${name}.${ext}`), put(name, texts)] as const));
  return droppedChanges(put("Joined", joined), kept, (at) => basename(at)).map((f) => `${f.at}: ${f.seen}. ${f.fix}.`);
}
const DRAFTS = { Rules: RULES, "Rules May": mays, "Rules June": junes };

describe("a file that two drafts of one text were joined into", () => {
  it("is told of a change that one of them made alone and that it lacks", () => {
    expect(dropped(drafted(RULES, { ...both, 4: RULES[4] ?? "" }), DRAFTS)).toEqual([
      'the text: "Rules May.docx" changes "Dogs stay on the lead." to "Dogs stay on the lead, also in the lane.", which nobody else touched, and the old words stand here. Take the change over, or say in your reply why it is left out.',
    ]);
  });

  it("is told of it by its slide in a deck", () => {
    expect(dropped(drafted(RULES, { ...both, 8: RULES[8] ?? "" }), DRAFTS, deck, "pptx")).toEqual([
      'slide 5 "Rules, part 5": "Rules June.pptx" changes "Windfalls belong to whoever picks them up." to "Windfalls go to the school.", which nobody else touched, and the old words stand here. Take the change over, or say in your reply why it is left out.',
    ]);
  });

  it("is told of a slide's notes that one of them wrote where the slide has none, whatever another changed on it", () => {
    const [gate, rent] = [["The mill has a new porch.", "Say who holds the second key."], ["Ask who pays in June."]];
    const may = drafted(mays, { 3: "The gate is locked at ten, and the key hangs at the inn." });
    const given = { Rules: deck(RULES), "Rules May": deck(may), "Rules June": noted(junes, { 1: gate, 3: rent }) };
    const joined = (notes: Readonly<Record<number, Texts>>): string[] => dropped(noted(drafted(may, JUNE), notes), given, (b) => b, "pptx");
    expect(joined({ 3: rent })).toEqual([
      'slide 2 "Rules, part 2": "Rules June.pptx" alone gives it notes, "The mill has a new porch.", and here it has none. Take the change over, or say in your reply why it is left out.',
    ]);
    expect(joined({ 1: gate, 3: rent })).toEqual([]);
    // Notes in other words stand there, and somebody wrote them.
    expect(joined({ 1: ["The porch of the mill is new, and a second key exists."], 3: rent })).toEqual([]);
  });

  it("is told of a text that one of them put in, by what it follows", () => {
    const more = { ...DRAFTS, "Rules June": drafted(RULES, JUNE, { 5: "Boats are tied to the north post." }) };
    expect(dropped(drafted(RULES, both), more)).toEqual([
      'the text: "Rules June.docx" alone puts in "Boats are tied to the north post." after "Fires are lit only in the ring by the pond.", and it is not here. Take the change over, or say in your reply why it is left out.',
    ]);
  });

  it("is told of what one of them took out, a passage at a time", () => {
    const out = { ...DRAFTS, "Rules June": junes.filter((_, i) => i !== 3 && i !== 4) };
    const has = drafted(mays, JUNE);
    expect(dropped(drafted(has, { 4: RULES[4] ?? "" }), { ...out, "Rules May": drafted(mays, { 4: RULES[4] ?? "" }) })).toEqual([
      'the text: "Rules June.docx" alone takes out "The gate is locked at dusk, and the key hangs i…" and 1 more line beside it, and they stand here. Take the change over, or say in your reply why it is left out.',
    ]);
    expect(dropped(has.filter((_, i) => i !== 3 && i !== 4), out)).toEqual([]);
  });

  it("is told of nothing where another draft changed a part of the passage, or put a line into it", () => {
    const [mine, out] = [drafted(mays, JUNE), { ...DRAFTS, "Rules June": junes.filter((_, i) => i !== 3 && i !== 4) }];
    expect(dropped(mine, out)).toEqual([]);
    const put = { ...out, "Rules May": drafted(mays, { 4: RULES[4] ?? "" }, { 3: "A second key lies at the inn." }) };
    expect(dropped(drafted(put["Rules May"], { 1: JUNE[1], 9: JUNE[8] }), put)).toEqual([]);
  });

  it("needs no first text beside two drafts that record what they changed", () => {
    const by = 'w:author="Ada Wrenfold" w:date="2027-02-01T09:00:00Z"';
    const recorded = (instead: Readonly<Record<number, string>>): Uint8Array =>
      bytesOf(wordFile("Rules.docx", RULES.map((t, i) => {
        const now = instead[i];
        return now === undefined ? para(t) : `<w:p><w:del w:id="${900 + i}" ${by}><w:r><w:delText xml:space="preserve">${t}</w:delText></w:r></w:del><w:ins w:id="${950 + i}" ${by}><w:r><w:t xml:space="preserve">${now}</w:t></w:r></w:ins></w:p>`;
      }).join("")));
    const given = { "Rules May": recorded(MAY), "Rules June": recorded(JUNE) };
    const joined = (texts: Texts): Uint8Array => word(texts);
    expect(dropped(joined(drafted(RULES, { ...both, 4: RULES[4] ?? "" })), given, (b) => b, "docx")).toEqual([expect.stringContaining('"Rules May.docx" changes "Dogs stay on the lead." to "Dogs stay on the lead, also in the lane."')]);
    expect(dropped(joined(drafted(RULES, both)), given, (b) => b, "docx")).toEqual([]);
  });

  it("quotes long texts from where they part", () => {
    const long = "The gate is locked at dusk, and the key hangs in the porch of the inn.";
    expect(dropped(drafted(RULES, both), { ...DRAFTS, "Rules May": drafted(mays, { 3: long }) })).toEqual([expect.stringContaining('changes "…porch of the mill." to "…porch of the inn.", which')]);
  });

  it("is told of nothing where it holds all, or lacks only what both changed", () => {
    expect(dropped(drafted(RULES, both), DRAFTS)).toEqual([]);
    expect(dropped(drafted(RULES, { ...both, 6: "The rent is due in June." }), DRAFTS)).toEqual([]);
  });

  it("is told of a line that stands twice where one of them changed it in one place, and of nothing where both did", () => {
    const twice = [...RULES, RULES[6] ?? ""];
    const [tenth, last] = ["The rent is due on the tenth of June.", "The rent is due on the last of June."];
    const [may, june] = [{ 2: MAY[2], 4: MAY[4], 7: MAY[7] }, { 1: JUNE[1], 8: JUNE[8] }];
    const given = { Rules: twice, "Rules May": drafted(twice, { ...may, 10: tenth }), "Rules June": drafted(twice, { ...june, 10: last }) };
    expect(dropped(drafted(twice, { ...may, ...june, 10: last }), given)).toEqual([]);
    expect(dropped(drafted(twice, { ...may, ...june }), { ...given, "Rules June": drafted(twice, june) }, deck, "pptx")).toEqual([
      expect.stringMatching(/^slide 6 "Rules, part 6": "Rules May.pptx" changes "The rent is due on the first of June." to "The rent is due on the tenth of June.", which nobody else touched, and the old words stand here/u),
    ]);
  });

  it("knows a row of a table by its first cell, where a row was put in below it too", () => {
    const file = (total: string, below: readonly Texts[] = [], rules: Texts = RULES) => (): Uint8Array =>
      bytesOf(wordFile("Rules.docx", [...rules.map((t) => para(t)), table(...[["Item", "Cost"], ["Gate posts", "£64"], ["Total", total], ...below].map((r) => r.map((c) => para(c))))].join("")));
    const say = (joined: () => Uint8Array, may: () => Uint8Array, june: () => Uint8Array): string[] => dropped(joined, { Rules: file("£420,000"), "Rules May": may, "Rules June": june }, (make) => make(), "docx");
    const [may, june] = [file("£427,500", [["Paid so far", "£90,000"]], mays), file("£448,000", [], junes)];
    const all = drafted(RULES, both);
    expect(say(file("£448,000", [["Paid so far", "£90,000"]], all), may, june)).toEqual([]);
    expect(say(file("£420,000", [["Paid so far", "£90,000"]], all), may, file("£420,000", [], junes))).toEqual([
      expect.stringMatching(/"Rules May.docx" changes "Total \| £420,000" to "Total \| £427,500", which nobody else touched, and the old words stand here/u),
    ]);
  });

  it("is told of nothing that a third draft changed too, though little of that one is in it", () => {
    const july = drafted(RULES, { 4: "Dogs stay at home.", 6: "The rent is due in July.", 0: "The orchard is let by the week." });
    expect(dropped(drafted(RULES, { ...both, 4: RULES[4] ?? "" }), { ...DRAFTS, "Rules July": july })).toEqual([]);
  });
});

describe("no such file", () => {
  it("is one made from the last of three versions, each made from the one before", () => {
    const later = drafted(mays, { 1: JUNE[1], 8: JUNE[8] });
    expect(dropped(drafted(later, { 4: RULES[4] ?? "" }), { Rules: RULES, "Rules May": mays, "Rules June": later })).toEqual([]);
  });

  it("is one made from one draft alone, or without the text they started from", () => {
    expect(dropped(drafted(mays, { 0: "The orchard is let by the year." }), DRAFTS)).toEqual([]);
    expect(dropped(drafted(RULES, { ...both, 4: RULES[4] ?? "" }), { "Rules May": mays, "Rules June": junes })).toEqual([]);
  });

  it("is one that lay there joined already, and has a change taken out at a later request", () => {
    const joined = drafted(RULES, both);
    expect(dropped(drafted(joined, { 4: RULES[4] ?? "" }), { ...DRAFTS, Joined: joined })).toEqual([]);
  });
});

type Row = readonly (string | number | null)[];
interface Book {
  readonly Costs: readonly Row[];
  readonly Dates?: readonly Row[];
  readonly Rates?: readonly Row[];
}
const COSTS: readonly Row[] = [
  ["Item", "Supplier", "Amount", "Note"],
  ["Signs", "Harbell", 64000, "quote of May"],
  ["Cameras", "Opteron", 198000, null],
  ["Planters", "Greenyard", 31500, null],
  ["Leaflets", "In house", 12000, null],
  ["Counts", "Tarn Data", 18500, "two years"],
  ["Bollards", "Harbell", 22000, null],
];
const DATES: readonly Row[] = [["Step", "Date", "Who"], ["Signs up", "12 March", "Ada"], ["Cameras live", "2 April", "Ben"]];
/** The costs with these cells, each by its row and column, a total under them, and rows taken out or put in. */
function costs(cells: Readonly<Record<string, string | number | null>>, { without = [], more = [] }: { readonly without?: readonly string[]; readonly more?: readonly Row[] } = {}): readonly Row[] {
  const rows = COSTS.map((row, r) => row.map((v, c) => (`${String(row[0])} ${COSTS[0]?.[c] ?? ""}` in cells && r > 0 ? (cells[`${String(row[0])} ${COSTS[0]?.[c] ?? ""}`] ?? null) : v)));
  const [head, first, ...others] = rows.filter((row) => !without.includes(String(row[0])));
  return [head ?? [], first ?? [], ...more, ...others];
}
function book({ Costs, Dates = DATES, ...more }: Book): Uint8Array {
  const sheets = Object.entries<readonly Row[]>({ Costs, Dates, ...more }).map(([name, rows]) => {
    const s = new XSheet(name);
    rows.forEach((row, r) => { row.forEach((v, c) => { if (v !== null) s.put(r + 1, c + 1, { v }); }); });
    if (name === "Costs") s.put(rows.length + 2, 3, { f: `SUM(C2:C${rows.length})`, v: 0 });
    return s;
  });
  return bytesOf(bookFile("Costs.xlsx", sheets));
}
const ADA = { "Cameras Amount": 214000, "Cameras Note": "with the masts", "Bollards Amount": 19000 };
const CEM = { "Signs Amount": 71500, "Leaflets Amount": 9500, "Counts Note": "three years" };

describe("a workbook that two copies of one were joined into", () => {
  const given = (ada: Book, cem: Book): Readonly<Record<string, Book>> => ({ Costs: { Costs: COSTS }, "Costs Ada": ada, "Costs Cem": cem });
  const told = (joined: Book, ada: Book = { Costs: costs(ADA) }, cem: Book = { Costs: costs(CEM) }): string[] => dropped(joined, given(ada, cem), book, "xlsx").map((l) => l.replace(". Take the change over, or say in your reply why it is left out.", ""));

  it("is told of a cell that one of them changed or filled in alone, by its place there", () => {
    expect(told({ Costs: costs({ ...ADA, ...CEM, "Leaflets Amount": 12000, "Cameras Note": null }) })).toEqual([
      'sheet "Costs", D3 ("Cameras", Note): "Costs Ada.xlsx" alone puts in "with the masts", and the cell is empty here',
      'sheet "Costs", C5 ("Leaflets", Amount): "Costs Cem.xlsx" changes 12000 to 9500, which nobody else touched, and the old one stands here',
    ]);
    expect(told({ Costs: costs({ ...ADA, ...CEM }) })).toEqual([]);
  });

  it("knows a row by its name where others were put in or taken out above it", () => {
    const [ada, cem] = [{ Costs: costs(ADA, { without: ["Planters"] }) }, { Costs: costs(CEM, { more: [["Lamps", "Lumenar", 8000, null]] }) }];
    const both = { without: ["Planters"], more: [["Lamps", "Lumenar", 8000, null]] };
    expect(told({ Costs: costs({ ...ADA, ...CEM }, both) }, ada, cem)).toEqual([]);
    expect(told({ Costs: costs({ ...ADA, ...CEM, "Leaflets Amount": 12000 }, both) }, ada, cem)).toEqual([expect.stringContaining('C5 ("Leaflets", Amount): "Costs Cem.xlsx" changes 12000 to 9500')]);
    expect(told({ Costs: costs({ ...ADA, ...CEM }) }, ada, cem)).toEqual([
      'sheet "Costs": "Costs Ada.xlsx" alone takes out the row "Planters | Greenyard | 31500", and it stands here',
      'sheet "Costs": "Costs Cem.xlsx" alone puts in the row "Lamps | Lumenar | 8000", and it is not here',
    ]);
  });

  it("is told of nothing that both changed, or that one took out where the other changed it", () => {
    const [ada, cem] = [{ Costs: costs({ ...ADA, "Signs Amount": 66000 }, { without: ["Counts"] }) }, { Costs: costs(CEM) }];
    expect(told({ Costs: costs({ ...ADA, ...CEM, "Signs Amount": 64000 }) }, ada, cem)).toEqual([]);
  });

  it("is told of a sheet that one of them put in", () => {
    const notes = (b: Book): Book => ({ ...b, Rates: [["Rate", "Per hour"], ["Fitter", 41], ["Driver", 33]] });
    expect(told({ Costs: costs({ ...ADA, ...CEM }) }, undefined, notes({ Costs: costs(CEM) }))).toEqual(['the file: "Costs Cem.xlsx" alone puts in the sheet "Rates", and it is not here']);
  });

  it("is told of what one changed where little of either is in it, and nothing but theirs", () => {
    const steps = (of: Readonly<Record<string, string>>): readonly Row[] => DATES.map((row) => [row[0] ?? "", of[String(row[0])] ?? row[1] ?? null, row[2] ?? null]);
    const ada = { Costs: costs({ ...ADA, "Signs Amount": 66000, "Counts Amount": 17000 }), Dates: steps({ "Signs up": "2 April" }) };
    const joined = { Costs: costs({ "Cameras Amount": 214000, "Bollards Amount": 19000, "Signs Amount": 71500, "Counts Note": "three years" }) };
    expect(told(joined, ada)).toEqual([
      'sheet "Costs", D3 ("Cameras", Note): "Costs Ada.xlsx" alone puts in "with the masts", and the cell is empty here',
      'sheet "Costs", C6 ("Counts", Amount): "Costs Ada.xlsx" changes 18500 to 17000, which nobody else touched, and the old one stands here',
      'sheet "Dates", B2 ("Signs up", Date): "Costs Ada.xlsx" changes "12 March" to "2 April", which nobody else touched, and the old one stands here',
      'sheet "Costs", C5 ("Leaflets", Amount): "Costs Cem.xlsx" changes 12000 to 9500, which nobody else touched, and the old one stands here',
    ]);
    // Figures of its own beside some of theirs: no file that they were joined into.
    expect(told({ Costs: costs({ "Cameras Amount": 214000, "Bollards Amount": 19000, "Signs Amount": 71500, "Counts Note": "three years", "Planters Amount": 40000, "Leaflets Amount": 800, "Signs Note": "new quote", "Planters Note": "in tubs" }) }, ada)).toEqual([]);
  });

  it("is none where one copy alone is in it, or the first workbook is not there", () => {
    expect(told({ Costs: costs({ ...ADA, "Leaflets Amount": 9500 }) })).toEqual([]);
    expect(dropped({ Costs: costs({ ...ADA, ...CEM, "Leaflets Amount": 12000 }) }, { Ada: { Costs: costs(ADA) }, Cem: { Costs: costs(CEM) } }, book, "xlsx")).toEqual([]);
  });
});
