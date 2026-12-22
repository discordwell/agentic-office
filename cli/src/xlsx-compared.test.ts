// The words a workbook's formulas compare its cells with, as in IF(A2="Timber",...): once a save calls the thing by
// another word in every row, no row is met any more and each formula shows its other answer, which no error tells of.
// The receipt names the formulas and the word to write. A row that goes from one state to the next is no such thing.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const PIECES = [
  ["Oak plank", "Timber", 120],
  ["Hemp coil", "Rope", 45],
  ["Ash oar", "Timber", 80],
  ["Red lead", "Paint", 30],
] as const;

interface Yard {
  /** The second column's header, and its words where they are others. */
  readonly head?: string;
  readonly words?: Readonly<Record<string, string>>;
  readonly place?: (row: number) => string;
  /** What a drop-down on that column offers. */
  readonly offers?: string;
}
const byKind = (row: number): string => `IF(OR(B${row}="Timber",B${row}="Cork"),"Loft","Shed")`;

/** A list of pieces, each with its kind, its pounds and the place it goes to by its kind; and a sum over it. */
function yard({ head = "Kind", place = byKind, words = {}, offers }: Yard = {}): string {
  const s = new XSheet("Stock");
  if (offers !== undefined) s.validations.push({ sqref: "B2:B9", type: "list", formula1: `"${offers}"` });
  s.line(1, 1, [{ v: "Piece" }, { v: head }, { v: "Pounds" }, { v: "Place" }]);
  PIECES.forEach(([piece, kind, pounds], k) =>
    s.line(k + 2, 1, [{ v: piece }, { v: words[kind] ?? kind }, { v: pounds }, { f: place(k + 2), v: kind === "Timber" ? "Loft" : "Shed" }]),
  );
  const sum = new XSheet("Sum");
  sum.line(1, 1, [{ v: "Timber weighs" }, { f: 'SUMPRODUCT((Stock!B2:B5="Timber")*Stock!C2:C5)', v: words["Timber"] === undefined ? 200 : 0 }]);
  return bookFile("Yard.xlsx", [s, sum]);
}
async function saved(file: string, from: string | RegExp, to: string): Promise<string[]> {
  await runAo(["open", file], {});
  const path = join(`${file}.ao`, "sheets", "Stock.md");
  const text = readFileSync(path, "utf8");
  const now = text.replaceAll(from, to);
  expect(now).not.toBe(text);
  writeFileSync(path, now);
  const out = await runAo(["save", file], {});
  expect(out.text).toContain("Saved ");
  return out.text.split("\n").filter((l) => /finds? nothing|still stands? in|looks? for|offers/u.test(l));
}

describe("a word that formulas compare cells with", () => {
  it("is named where the save calls it by another in every row, with what the formulas show now", async () => {
    expect(await saved(yard(), "| Timber |", "| Wood |")).toEqual([
      'Stock!D2 and 3 more formulas: they look for "Timber" in Stock!B1:B5, which says "Wood" since this work, so they find nothing and show Shed. Write "Wood" in the formulas, unless it means something else.',
      'Sum!B1: its formula looks for "Timber" in Stock!B2:B5, which says "Wood" since this work, so it finds nothing and shows 0. Write "Wood" in the formula, unless it means something else.',
    ]);
  });

  it("is named until each formula has the new word", async () => {
    const file = yard();
    await saved(file, "| Timber |", "| Wood |");
    const sum = join(`${file}.ao`, "sheets", "Sum.md");
    writeFileSync(sum, readFileSync(sum, "utf8").replace('"Timber"', '"Wood"'));
    expect((await runAo(["save", file], {})).text).toContain("Saved ");
    const closed = await runAo(["close", file], {});
    expect(closed.exit).toBe(1);
    expect(closed.text).toContain('- Stock!D2 and 3 more formulas: they look for "Timber" in Stock!B1:B5');
    expect(closed.text).not.toContain("Sum!B1");
  });

  it("is named where a drop-down offers the old word and not the new, and is not where it offers both", async () => {
    const lines = await saved(yard({ offers: "Timber,Rope,Paint" }), "| Timber |", "| Wood |");
    expect(lines.map((l) => l.replace(/: .*$/u, ""))).toEqual(["Stock!D2 and 3 more formulas", "Sum!B1", "The drop-down on Stock!B2:B9"]);
    expect(await saved(yard({ offers: "Timber,Rope,Paint,Wood" }), "| Timber |", "| Wood |")).toEqual([]);
  });

  it("is not named where one row goes to another kind", async () => {
    expect(await saved(yard(), "Oak plank | Timber", "Oak plank | Cork")).toEqual([]);
  });

  it("is not named where every row goes from one state to the next", async () => {
    const place = (row: number): string => `IF(B${row}="Open","Loft","Shed")`;
    const file = yard({ head: "Status", place, words: { Timber: "Open", Rope: "Billed" } });
    expect(await saved(file, "| Open |", "| Billed on 3 May |")).toEqual([]);
  });

  it("is named under a header State where the words are not states", async () => {
    const lines = await saved(yard({ head: "State", offers: "Timber,Rope,Paint" }), "| Timber |", "| Wood |");
    expect(lines.map((l) => l.replace(/: .*$/u, ""))).toEqual(["Stock!D2 and 3 more formulas", "Sum!B1", "The drop-down on Stock!B2:B9"]);
  });

  it("is not named where every row goes to the next stage, whatever its words", async () => {
    const place = (row: number): string => `IF(B${row}="In review","Loft","Shed")`;
    const file = yard({ head: "Stage", place, words: { Timber: "In review", Rope: "With the printer" } });
    expect(await saved(file, "| In review |", "| At the binder |")).toEqual([]);
  });

  it("is not named where a formula of the list gives its other answer", async () => {
    const s = new XSheet("Tides");
    s.line(1, 1, [{ v: "Day" }, { v: "Feet" }, { v: "Water" }, { v: "Boats" }]);
    [9, 8].forEach((feet, k) =>
      s.line(k + 2, 1, [{ v: `Day ${k + 1}` }, { v: feet }, { f: `IF(B${k + 2}>6,"Deep","Shallow")`, v: "Deep" }, { f: `IF(C${k + 2}="Deep","Out","In")`, v: "Out" }]),
    );
    const file = bookFile("Tides.xlsx", [s]);
    await runAo(["open", file], {});
    const path = join(`${file}.ao`, "sheets", "Tides.md");
    writeFileSync(path, readFileSync(path, "utf8").replace(/\b9\b/u, "5").replace(/\b8\b/u, "4"));
    const out = await runAo(["save", file], {});
    expect(out.text).toContain("Shallow");
    expect(out.text).not.toMatch(/finds? nothing/u);
  });

  it("is not named where the save asks the formulas for another word", async () => {
    expect(await saved(yard(), /"Timber"/gu, '"Heavy"')).toEqual([]);
  });
});

describe("a word a rule of the sheet holds", () => {
  /** The yard with two colour rules on its kinds, and a drop-down that offers them. */
  const ruled = (offers: string): string => {
    const s = new XSheet("Stock");
    s.line(1, 1, [{ v: "Piece" }, { v: "Kind" }]);
    PIECES.forEach(([piece, kind], k) => s.line(k + 2, 1, [{ v: piece }, { v: kind }]));
    s.validations.push({ sqref: "B2:B9", type: "list", formula1: `"${offers}"` });
    s.conditional.push({ sqref: "A2:A9", formula: '$B2="Timber"', dxf: "good" });
    s.conditional.push({ sqref: "B2:B9", formula: 'OR(B2="Timber",B2="Cork")', dxf: "alert" });
    s.conditional.push({ sqref: "B2:B9", formula: 'B2="Paint"', dxf: "alert" });
    return bookFile("Yard.xlsx", [s]);
  };

  it("is named by the rule's cells where the save calls the thing by another, and gone once it is written there", async () => {
    const file = ruled("Timber,Rope,Paint");
    expect(await saved(file, "| Timber", "| Wood")).toEqual([
      'The colour rules on Stock!A2:A9 and Stock!B2:B9: they look for "Timber" in Stock!B1:B5, which says "Wood" since this work. Write "Wood" on their lines in format.md, unless it means something else.',
      'The drop-down on Stock!B2:B9: it offers "Timber", which Stock!B1:B5 calls "Wood" since this work. Write "Wood" for it on its line in format.md, unless it means something else.',
    ]);
    const path = join(`${file}.ao`, "format.md");
    const write = async (change: (text: string) => string): Promise<string> => {
      writeFileSync(path, change(readFileSync(path, "utf8")));
      expect((await runAo(["save", file], {})).text).toContain("Saved ");
      return (await runAo(["close", file], {})).text;
    };
    const one = await write((t) => t.replace('$B2="Timber"', '$B2="Wood"').replace("one of: Timber", "one of: Wood"));
    expect(one).toContain("Not closed yet");
    expect(one).toContain('- The colour rule on Stock!B2:B9: it looks for "Timber" in Stock!B1:B5');
    expect(one).not.toContain("drop-down");
    expect(await write((t) => t.replaceAll("Timber", "Wood"))).toMatch(/^Closed: /u);
  });

  /** The receipt of a save that changes the pieces' lines so. */
  const receiptOf = async (file: string, change: (text: string) => string): Promise<string> => {
    await runAo(["open", file], {});
    const path = join(`${file}.ao`, "sheets", "Stock.md");
    writeFileSync(path, change(readFileSync(path, "utf8")));
    return (await runAo(["save", file], {})).text;
  };

  it("is asked of the drop-down alone, where another line asked for the old word back", async () => {
    const text = await receiptOf(ruled("Timber,Rope,Paint"), (t) => t.replaceAll("| Timber", "| Wood"));
    expect(text).not.toContain("not one of its list's choices");
    expect(text).toContain('Write "Wood" for it on its line in format.md');
  });

  it("does not hide a cell of the save that holds a word of its own", async () => {
    const text = await receiptOf(ruled("Timber,Rope,Paint"), (t) => t.replaceAll("| Timber", "| Wood").replace("| Rope", "| Twine"));
    expect(text).toContain("Stock!B3 took Twine, which is not one of its list's choices (list: Timber, Rope, Paint): write one of them");
    expect(text).toContain('Write "Wood" for it on its line in format.md');
  });

  it("is asked back where only some of its rows say another", async () => {
    const text = await receiptOf(ruled("Timber,Rope,Paint"), (t) => t.replace("| Timber", "| Wood"));
    expect(text).toContain("Stock!B2 took Wood, which is not one of its list's choices");
    expect(text).not.toContain("since this work");
  });

  it("is asked of the drop-down however many formulas look for it", async () => {
    const s = new XSheet("Stock");
    s.line(1, 1, [{ v: "Piece" }, { v: "Kind" }, { v: "Place" }]);
    PIECES.forEach(([piece, kind], k) => s.line(k + 2, 1, [{ v: piece }, { v: kind }, { f: byKind(k + 2), v: "Shed" }]));
    ["Loft", "Shed", "Cork"].forEach((w, k) => s.line(k + 8, 5, [{ f: `COUNTIFS(B$2:B$${k + 5},"Timber")`, v: 2 }, { v: w }]));
    s.validations.push({ sqref: "B2:B5", type: "list", formula1: '"Timber,Rope,Paint"' });
    const text = await receiptOf(bookFile("Yard.xlsx", [s]), (t) => t.replaceAll("| Timber", "| Wood"));
    expect(text).not.toContain("not one of its list's choices");
    expect(text).toContain('The drop-down on Stock!B2:B5: it offers "Timber"');
  });

  it("is asked of the cell a drop-down reads it from", async () => {
    const s = new XSheet("Stock");
    s.line(1, 1, [{ v: "Piece" }, { v: "Kind" }]);
    PIECES.forEach(([piece, kind], k) => s.line(k + 2, 1, [{ v: piece }, { v: kind }]));
    s.validations.push({ sqref: "B2:B5", type: "list", formula1: "Chandlery!$A$1:$A$3" });
    const kinds = new XSheet("Chandlery");
    ["Rope", "Timber", "Paint"].forEach((w, k) => kinds.line(k + 1, 1, [{ v: w }]));
    const text = await receiptOf(bookFile("Yard.xlsx", [s, kinds]), (t) => t.replaceAll("| Timber", "| Wood"));
    expect(text).not.toContain("not one of its list's choices");
    expect(text).toContain(
      'The drop-down on Stock!B2:B5: it offers "Timber", which Stock!B1:B5 calls "Wood" since this work. Write "Wood" in Chandlery!A2, which it reads, unless it means something else.',
    );
  });

  it("is named in a workbook the same work made, and until it is written there", async () => {
    const file = join(dirname(ruled("Timber")), "Hoard.xlsx");
    await runAo(["new", file], {});
    const sheet = join(`${file}.ao`, "sheets", "Sheet1.md");
    const rows = PIECES.map(([piece, kind], k) => `${k + 2} | ${piece} | ${kind} | =IF(B${k + 2}="Timber","Loft","Shed")`);
    writeFileSync(sheet, `1 | Piece | Kind | Place\n${rows.join("\n")}\n`);
    const format = join(`${file}.ao`, "format.md");
    writeFileSync(format, `${readFileSync(format, "utf8")}\n## Sheet1\nvalidation B2:B5: takes one of: Timber, Rope, Paint\n`);
    const save = async (path: string, from: string, to: string): Promise<string> => {
      const text = readFileSync(path, "utf8");
      expect(text).toContain(from);
      writeFileSync(path, text.replaceAll(from, to));
      return (await runAo(["save", file], {})).text;
    };
    expect(await save(sheet, "Oak plank", "Hornbeam plank")).not.toContain("since this work");
    const renamed = await save(sheet, "| Timber |", "| Wood |");
    expect(renamed).toContain('they look for "Timber" in Sheet1!B1:B5, which says "Wood" since this work');
    expect(renamed).toContain('The drop-down on Sheet1!B2:B5: it offers "Timber"');
    expect(renamed).not.toContain("not one of its list's choices");
    await save(sheet, "Ash oar", "Ash oars");
    const closed = (await runAo(["close", file], {})).text;
    expect(closed).toContain('they look for "Timber" in Sheet1!B1:B5');
    expect(closed).toContain('it offers "Timber"');
    await save(format, "one of: Timber", "one of: Wood");
    await save(sheet, '"Timber"', '"Wood"');
    expect((await runAo(["close", file], {})).text).not.toContain("Timber");
  });

  it("is not named where the drop-down offers both, nor where one row goes to another kind", async () => {
    expect(await saved(ruled("Timber,Rope,Paint,Wood"), "| Timber", "| Wood")).toEqual([]);
    expect(await saved(ruled("Timber,Rope,Paint"), "Oak plank | Timber", "Oak plank | Paint")).toEqual([]);
  });
});
