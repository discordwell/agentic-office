// ao check on a workbook that something else than ao changed, against the workbook as it was: what is gone, formulas
// and stored values that are not what they were, and what rows put in left behind; and nothing where all moved with them.
import { copyFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet, type XCell } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ao = (...args: string[]): Promise<{ exit: number; text: string }> => runAo(args, NO_RENDERER);
async function findings(now: string, old: string): Promise<string[]> {
  const { exit, text } = await ao("check", now, "--against", old);
  const lines = text.split("\n").filter((l) => l.startsWith("- "));
  expect(exit).toBe(lines.length === 0 ? 0 : 1);
  return lines;
}

interface Pots {
  /** Rows put in above the header, which nothing was moved for where `moved` is false. */
  readonly above?: number;
  readonly moved?: boolean;
  /** What a line's takings hold; the formula with its value where it is left out. */
  readonly takings?: (row: number, value: number) => XCell;
  readonly more?: (s: XSheet) => void;
}
/** Sheet "Glazes": three glazes with the pots sold, a price and their product, and a total under them. */
function pots({ above = 0, moved = true, takings, more }: Pots = {}): XSheet {
  const s = new XSheet("Glazes");
  const by = moved ? above : 0;
  s.cols.push({ min: 1, max: 4, width: 14 });
  if (above > 0) s.put(1, 1, { v: "Spring prices" });
  s.line(1 + above, 1, [{ v: "Glaze" }, { v: "Sold" }, { v: "Price" }, { v: "Takings" }]);
  for (const [k, name] of ["Celadon", "Tenmoku", "Shino"].entries()) {
    const [row, value] = [k + 2, 10 * (k + 1) * 6];
    const cell = takings?.(row + above, value) ?? { f: `B${row + by}*C${row + by}`, v: value };
    s.line(row + above, 1, [{ v: name }, { v: 10 * (k + 1) }, { v: 6 }, cell]);
  }
  s.line(5 + above, 1, [{ v: "Total" }, null, null, { f: `SUM(D${2 + by}:D${4 + by})`, v: 360 }]);
  more?.(s);
  return s;
}
const book = (s: XSheet, ...others: XSheet[]): string => bookFile("Glazes.xlsx", [s, ...others]);

describe("ao check on a workbook against the workbook as it was", () => {
  it("names what a sheet lost in one line, and a sheet that is gone", async () => {
    const old = book(
      pots({
        more: (s) => {
          s.notes.push({ ref: "C2", author: "Shopkeeper", text: "Raised in May" });
          s.validations.push({ sqref: "A2:A4", type: "list", formula1: '"Celadon,Tenmoku,Shino"' });
          s.freeze = { rows: 1, cols: 0 };
        },
      }),
      ((s) => (s.put(1, 1, { v: "Suppliers" }), s))(new XSheet("Suppliers")),
    );
    expect(await findings(book(pots()), old)).toEqual([
      '- the workbook: the sheet "Suppliers" is gone.',
      '- sheet "Glazes": the note "Raised in May" at C2, the drop-down list on A2:A4 and the frozen rows and columns are gone.',
    ]);
  });

  it("names a note that says its figure was typed in, once a formula stands there, and no other note", async () => {
    const at = (total: XCell, note: string): string => book(pots({ more: (s) => { s.put(2, 6, total); s.notes.push({ ref: "F2", author: "Shopkeeper", text: note }); } }));
    const fixed = "Settled with the inn in May. Typed in so it stays.";
    expect(await findings(at({ f: "C2*2", v: 90 }, fixed), at({ v: 90 }, fixed))).toEqual([
      '- sheet "Glazes", F2: the note there says "Typed in so it stays", and the cell holds a formula now. Put the typed figure back, or tell the person that the note is no longer so.',
    ]);
    expect(await findings(at({ v: 95 }, fixed), at({ v: 90 }, fixed))).toEqual([]);
    expect(await findings(at({ f: "C2*2", v: 90 }, "Not typed in: it follows the price."), at({ v: 90 }, "Not typed in: it follows the price."))).toEqual([]);
  });

  it("takes a sheet whose rows stand in a new one, in another form, for no loss, and names one of which half the rows stand nowhere", async () => {
    const rates = ((s) => (s.line(1, 1, [{ v: "Month" }, { v: "Clay a bag" }]), s.line(2, 1, [{ v: "March" }, { v: 14.5 }]), s))(new XSheet("Clay"));
    const firings = ["Bowls for the inn", "Jugs for the fair", "Tiles for the porch", "Cups for the school", "Plates for the mill", "Vases for the hall"].map((what, k) => ({ what, day: k + 2, cost: 31.5 + 7 * k }));
    const log = new XSheet("Kiln log");
    log.line(1, 1, [{ v: "MARCH" }]);
    for (const [k, f] of firings.entries()) log.line(k + 2, 1, [{ v: `${String(f.day)} March` }, { v: f.what }, { v: f.cost }, { v: "RT" }]);
    log.line(8, 1, [{ v: "March total" }, { v: 294 }]);
    const table = (rows: number): XSheet => {
      const s = new XSheet("Firings");
      s.line(1, 1, ["Who", "What", "Cost", "Day"].map((v) => ({ v })));
      for (const [k, f] of firings.slice(0, rows).entries()) s.line(k + 2, 1, [{ v: "RT" }, { v: f.what }, { v: f.cost }, { v: 46100 + f.day, s: "date" }]);
      return s;
    };
    const old = book(log, rates);
    expect((await findings(book(table(6), rates), old)).filter((l) => l.includes("gone"))).toEqual([]);
    expect(await findings(book(table(3), rates), old)).toContainEqual('- the workbook: the sheet "Kiln log" is gone.');
    // What people wrote beside the rows is named where neither a note nor a cell of the new workbook holds it.
    for (const [ref, text] of [["B2", "Two of them cracked"], ["B4", "The porch pays in May"], ["B5", "Glazed twice"]] as const) log.notes.push({ ref, author: "Potter", text });
    const kept = table(6);
    kept.notes.push({ ref: "B4", author: "Potter", text: "The porch pays in May" });
    kept.put(6, 5, { v: "Glazed twice" });
    expect((await findings(book(kept, rates), book(log, rates))).filter((l) => l.includes("gone"))).toEqual(['- sheet "Kiln log" as it was: the note "Two of them cracked" at B2 is gone.']);
    // So is a sentence in a row of its own, and no title.
    log.line(9, 1, [{ v: "The firings of the spring as the potter wrote them down" }]);
    log.line(10, 1, [{ v: "The key of the shed hangs behind the door of the office." }]);
    const both = '- sheet "Kiln log" as it was: the note "Two of them cracked" at B2 and the sentence "The key of the shed hangs behind the door of th…" at A10 are gone.';
    expect((await findings(book(kept, rates), book(log, rates))).filter((l) => l.includes("gone"))).toEqual([both]);
    kept.line(9, 1, [{ v: "The shed key hangs behind the door of the office." }]);
    expect((await findings(book(kept, rates), book(log, rates))).filter((l) => l.includes("sentence"))).toEqual([]);
  });

  it("names formulas that are typed numbers now", async () => {
    const [line, ...rest] = await findings(book(pots({ takings: (_, v) => ({ v }) })), book(pots()));
    expect(rest).toEqual([]);
    expect(line).toBe(
      '- sheet "Glazes", D2:D4: 3 typed numbers stand where formulas like `=B2*C2` were: they stay as they are when the figures behind them change. Have formulas reckon them, or say in your reply why they are numbers now.',
    );
  });

  it("names once the headings of a row that are cut off, with the width each column needs", async () => {
    const sheet = (words: readonly string[]): string => {
      const s = new XSheet("Kiln");
      s.cols.push({ min: 1, max: 5, width: 9 });
      s.line(1, 1, words.map((v) => ({ v })));
      s.line(2, 1, words.map((_, k) => ({ v: k + 1 })));
      return book(s);
    };
    const long = ["Firings in the spring", "Pots in each firing", "Pots that cracked", "Sold at the kiln door", "Left"];
    expect(await findings(sheet(long), sheet(["Firings", "Pots", "Cracked", "Sold", "Left"]))).toEqual([
      expect.stringMatching(/^- sheet "Kiln", A1, B1, C1 and 1 more: show their text cut off by the next cell\. Set the width of column A to \d+(?:\.\d+)?, B to [\d.]+, C to [\d.]+, D to [\d.]+, or wrap them\.$/u),
    ]);
  });

  it("asks for no wrap in the old width of a column whose figures take a wider one, whatever pages that prints", async () => {
    const sheet = (head: string, takings: number): string => {
      const s = new XSheet("Kiln");
      s.cols.push({ min: 1, max: 1, width: 76 }, { min: 2, max: 2, width: 6 });
      s.line(1, 1, [{ v: "Day" }, { v: head }, { v: "Left" }]);
      s.line(2, 1, [{ v: 1 }, { v: takings, s: { numFmt: "#,##0.00" } }, { v: 3 }]);
      return book(s);
    };
    const was = sheet("Pots", 3);
    expect(await findings(sheet("All takings", 12345678.5), was)).toEqual([expect.stringMatching(/B2: shows ###.* Width 14 shows it .*set that width on B/u), expect.stringMatching(/B1: shows its text cut off by the next cell\. Width 14 shows it whole \(it is 6\): set that width on B, or wrap it/u)]);
    expect(await findings(sheet("Takings of the pots", 12345678.5), was)).toEqual([expect.stringMatching(/B2: shows ###.* Width 14 shows it .*set that width on B/u), expect.stringMatching(/B1: .* Set width 14 on B, as its figures take it, and wrap it.*: one line would take width \d+\./u)]);
  });

  it("asks for one width of a column whose heading and figures are both cut, the one that shows both", async () => {
    const sheet = (head: string, takings: number): string => {
      const s = new XSheet("Kiln");
      s.cols.push({ min: 1, max: 3, width: 6 });
      s.line(1, 1, [{ v: "Day" }, { v: head }, { v: "Left" }]);
      s.line(2, 1, [{ v: 1 }, { v: takings, s: { numFmt: "#,##0.00" } }, { v: 3 }]);
      return book(s);
    };
    const said = await findings(sheet("Takings of all the pots", 12345678.5), sheet("Pots", 3));
    const widths = said.flatMap((l) => / Width ([\d.]+) shows .*set that width on B/u.exec(l)?.[1] ?? []);
    expect({ said, widths: new Set(widths).size, lines: widths.length }).toEqual({ said: [expect.stringContaining("B2: shows ###"), expect.stringContaining("B1: shows its text cut off")], widths: 1, lines: 2 });
    expect(Number(widths[0])).toBeGreaterThan(15);
  });

  it("names headings in white whose dark fill is gone, and not words the sheet wrote in white before", async () => {
    const white = (c: XCell): XCell => ({ ...c, s: "white" });
    const headed = (row: number, dress: (c: XCell) => XCell): string => {
      const s = pots();
      s.line(1, 1, ["Glaze", "Sold", "Price", "Takings"].map((v) => (row === 1 ? dress({ v }) : { v })));
      if (row !== 1) s.put(row, 1, dress({ v: "Counted by the shop" }));
      return book(s);
    };
    expect(await findings(headed(1, white), headed(1, (c) => c))).toEqual([
      '- sheet "Glazes", A1:D1: "Glaze", "Sold", "Price" and 1 more are there and nobody sees them: FFFFFF on FFFFFF. Give them a fill that shows them, or a font colour that reads.',
    ]);
    expect(await findings(headed(9, white), headed(8, white))).toEqual([]);
  });

  it("leaves a plain number that stood at its address before, whatever row the change put on its number", async () => {
    const glazes = (...rows: XCell[][]): string => {
      const s = new XSheet("Glazes");
      for (const [k, row] of rows.entries()) s.line(k + 1, 1, row);
      return book(s);
    };
    const [head, set, plain] = [[{ v: "Glaze" }, { v: "Price" }], [{ v: "Ash" }, { v: 12.5, s: "money" as const }], [{ v: "Ash" }, { v: 12.5 }]];
    expect(await findings(glazes([{ v: "Spring prices" }], head, plain), glazes(head, set, plain))).toEqual([]);
  });

  it("stores the value of an array formula in one cell, and says how many of those over several hold none still", async () => {
    const one: XCell = { f: "SUM(B2:B4*C2:C4)", store: { kind: "array", ref: "D7", dynamic: false } };
    const over: XCell = { f: "B2:B4*2", store: { kind: "array", ref: "E2:E4", dynamic: false } };
    const more = (s: XSheet): void => void (s.put(7, 4, one), s.put(2, 5, over));
    const now = book(pots({ more }));
    const { text } = await ao("check", now, "--against", book(pots()), "--values");
    expect(text).toMatch(/^Stored the value of 1 formula: 1 had none: Glazes!D7 "" → 360/u);
    expect(text).toContain(" 1 formula holds none still, as ao does not work it out: Glazes!E2. Excel stores it when it saves the file.");
    expect(text).toMatch(/1 of 6 formulas hold no stored value: .+ Open it in Excel and save it, or say in your reply that Excel fills them when it opens the file\.$/mu);
    expect((await ao("check", now)).text).toMatch(/1 of 6 formulas hold no stored value: .+ Open it in Excel and save it/u);
    expect((await ao("check", now, "--values")).text).toMatch(/^No value stored\. 1 formula holds none still/u);
  });

  it("leaves an error that stood before where the change took its stored value, and names one that is new", async () => {
    const seek = (words: string, value?: XCell["v"]): XCell => ({ f: `VLOOKUP("${words}",A2:C4,3,FALSE)`, ...(value === undefined ? {} : { v: value }) });
    const with7 = (c: XCell, more?: XCell): string => book(pots({ more: (s) => (s.put(7, 4, c), more === undefined ? undefined : s.put(8, 4, more)) }));
    const old = with7(seek("Raku", { error: "#N/A" }), seek("Shino", 6));
    const lines = (now: string): Promise<string[]> => findings(now, old);
    expect((await lines(with7(seek("Raku"), seek("Shino")))).filter((l) => l.includes("#N/A"))).toEqual([]);
    expect((await lines(with7(seek("Raku"), seek("Ash")))).filter((l) => l.includes("#N/A"))).toEqual([expect.stringMatching(/^- Glazes!D8: its formula comes to #N\/A/u)]);
  });

  it("names formulas with no stored value, and stores what they come to where asked", async () => {
    const old = book(pots());
    const now = book(pots({ takings: (row) => ({ f: `B${row}*C${row}` }) }));
    const [line] = await findings(now, old);
    expect(line).toMatch(/3 of 4 formulas hold no stored value: .+ Run ao check on it with --values, which works them out and stores them\.$/u);
    const stored = await ao("check", now, "--against", old, "--values");
    expect(stored.text).toMatch(/^Stored the values of 3 formulas: /u);
    expect(await findings(now, old)).toEqual([]);
  });

  it("names every formula where it says that none holds a stored value, those that come to an empty text too", async () => {
    const more = (s: XSheet): void => {
      s.put(5, 4, { f: "SUM(D2:D4)" });
      for (const row of [2, 3, 4]) s.put(row, 5, { f: `IF(B${row}>25,"Fire more","")` });
    };
    const now = book(pots({ takings: (row) => ({ f: `B${row}*C${row}` }), more }));
    expect(await findings(now, book(pots()))).toEqual([expect.stringMatching(/^- the workbook, Glazes!D2:D5 and Glazes!E2:E4: none of the 7 formulas holds a stored value: /u)]);
  });

  it("says nothing of more formulas with no stored value where the old workbook held none at all", async () => {
    const bare = (more: number): string =>
      book(pots({ takings: (row) => ({ f: `B${row}*C${row}` }), more: (s) => (s.put(5, 4, { f: "SUM(D2:D4)" }), Array.from({ length: more }, (_, k) => s.put(6 + k, 4, { f: `D5*${k + 2}` }))) }));
    expect(await findings(bare(2), bare(0))).toEqual([]);
    expect(await findings(bare(2), book(pots()))).toEqual([expect.stringContaining("none of the 6 formulas holds a stored value")]);
  });

  it("says nothing of a formula with no stored value that comes to an empty text", async () => {
    const noted = (most: number): string => book(pots({ more: (s) => [2, 3, 4].forEach((row) => s.put(row, 5, { f: `IF(B${row}>${most},"Fire more","")` })) }));
    expect(await findings(noted(100), book(pots()))).toEqual([]);
    expect(await findings(noted(25), book(pots()))).toEqual([expect.stringMatching(/^- the workbook, Glazes!E4: 1 of 7 formulas hold no stored value/u)]);
  });

  it("counts every formula that holds no value where ao cannot tell which come to nothing, and says to store only what it works out", async () => {
    const due = (row: number): XCell => ({ f: `IF(A${row}="","",TODAY()+B${row})` });
    const now = (last: XCell): string => book(pots({ takings: due, more: (s) => (s.put(5, 4, last), s.put(6, 4, { f: "SUM(B2:B4)", v: 90 })) }));
    const [line] = await findings(now({ f: "MAX(D2:D4)" }), book(pots()));
    expect(line).toMatch(/^- the workbook, Glazes!D2:D5: 4 of 5 formulas hold no stored value: .+ Open it in Excel and save it, or say in your reply that Excel fills them when it opens the file\.$/u);
    const some = book(pots({ takings: (row) => (row === 4 ? { f: `TODAY()+B${row}` } : { f: `B${row}*C${row}` }), more: (s) => s.put(6, 4, { f: "SUM(B2:B4)", v: 90 }) }));
    expect((await findings(some, book(pots())))[0]).toMatch(/ 3 of 5 formulas hold no stored value: .+ Run ao check on it with --values, which works out 2 of them and stores them; Excel fills the rest when it opens the file\.$/u);
  });

  it("names a stored value from before a figure it reads changed, and not what is left of a sum that comes to nothing", async () => {
    const even = (s: XSheet): void => (s.put(2, 5, { v: 100000.1 }), s.put(3, 5, { v: 200000.2 }), s.put(4, 5, { v: 300000.3 }), s.put(8, 5, { f: "E2+E3-E4", v: 100000.1 + 200000.2 - 300000.3 }));
    const dearer = book(pots({ more: (s) => (s.put(2, 3, { v: 9 }), even(s)) }));
    const [line, ...rest] = await findings(dearer, book(pots({ more: even })));
    expect(rest).toEqual([]);
    expect(line).toContain(`Glazes!D2 and Glazes!D5: Glazes!D2 shows "60" and comes to "90"; 1 more`);
  });

  it("names formulas that stayed where they were while rows went in above them, and nothing where they moved", async () => {
    const old = book(pots());
    const [line] = await findings(book(pots({ above: 2, moved: false })), old);
    expect(line).toBe(
      '- sheet "Glazes", D4, D5, D6 and 1 more: their formulas read other cells than before: rows moved and `=B2*C2` stayed as it was, while what it read in B2 stands in B4 now. Make each read the cells it read before.',
    );
    expect(await findings(book(pots({ above: 2 })), old)).toEqual([]);
  });

  it("follows cells to the right of a column put in, and takes its heading for no row a total leaves out", async () => {
    const s = new XSheet("Glazes");
    s.cols.push({ min: 1, max: 5, width: 14 });
    s.line(1, 1, [{ v: "Glaze" }, { v: "Sold" }, { v: "Kiln" }, { v: "Price" }, { v: "Takings" }]);
    for (const [k, name] of ["Celadon", "Tenmoku", "Shino"].entries())
      s.line(k + 2, 1, [{ v: name }, { v: 10 * (k + 1) }, { v: k + 1 }, { v: 6 }, { f: `B${k + 2}*D${k + 2}`, v: 60 * (k + 1) }]);
    s.line(5, 1, [{ v: "Total" }, null, null, null, { f: "SUM(E2:E4)", v: 360 }]);
    const kilns = new XSheet("Kilns");
    kilns.cols.push({ min: 1, max: 2, width: 14 });
    kilns.line(1, 1, [{ v: "Third kiln" }, { f: 'COUNTIF(Glazes!C2:C4,"3")', v: 1 }]);
    expect(await findings(book(s, kilns), book(pots()))).toEqual([]);
  });

  it("names the text a new sheet shows cut off", async () => {
    const s = new XSheet("Clay");
    s.cols.push({ min: 1, max: 2, width: 9 });
    s.line(1, 1, [{ v: "Stoneware from the pit behind the workshop" }, { v: 12 }]);
    expect(await findings(book(pots(), s), book(pots()))).toEqual([expect.stringMatching(/^- sheet "Clay", A1: shows its text cut off by the next cell\./u)]);
  });

  it("takes a form's line that was filled in for the line it was", async () => {
    const form = (filled: boolean): XSheet => {
      const s = new XSheet("Return");
      s.cols.push({ min: 1, max: 2, width: 24 });
      for (const [k, name] of ["Celadon", "Tenmoku", "Shino", "Total"].entries())
        s.line(k + 1, 1, filled ? [{ v: name }, k === 3 ? { f: "SUM(B1:B3)", v: 6 } : { v: k + 1 }] : [{ v: name }]);
      if (filled) s.line(9, 1, [{ v: "Total" }]);
      return s;
    };
    const lines = (n: number): XSheet => ((s) => (s.line(1, 1, [{ v: "Kiln" }, { f: `COUNTA(Return!A${n}:A4)`, v: 3 }]), s))(new XSheet("Kiln"));
    expect(await findings(book(form(true), lines(2)), book(form(false), lines(2)))).toEqual([]);
  });

  it("takes an error a formula gives by NA() for a gap in a chart, and names the same error out of a lookup", async () => {
    const gap = (f: string): string => book(pots({ more: (s) => s.line(8, 1, [{ v: "Raku" }, { v: "none" }, { f, v: { error: "#N/A" } }]) }));
    for (const f of ["IF(ISNUMBER(B8),B8,NA())", "NA()"]) expect(await findings(gap(f), book(pots()))).toEqual([]);
    expect(await findings(gap("VLOOKUP(B8,A2:C4,3,FALSE)"), book(pots()))).toEqual([expect.stringContaining('sheet "Glazes", C8: shows #N/A in place of a value')]);
  });

  it("names cells and sheets, and no file or line of a folder, whatever the fault and the sheet's name", async () => {
    const firing = (now: boolean): XSheet => {
      const s = new XSheet("Kiln log 2");
      s.cols.push({ min: 1, max: 4, width: 11 }, { min: 5, max: 5, width: 4 });
      s.line(1, 1, [{ v: "Kiln" }, { v: "Cones" }, { v: "Shelves" }, { v: "Each" }, { v: "Gas" }]);
      s.line(2, 1, [{ v: "North" }, { v: 12 }, now ? null : { v: 3 }, { f: "B2/C2", v: now ? { error: "#DIV/0!" } : 4 }, { v: now ? 1250000 : 12, s: { numFmt: "#,##0" } }]);
      s.line(3, 1, [{ v: now ? "The small one behind the shed" : "Shed" }, { v: 9 }, { v: 3 }, { f: "B3/C3", v: 3 }, { v: 12 }]);
      s.line(4, 1, [{ v: "Closed" }]);
      s.line(6, 1, [{ v: "Keeper" }, { v: "Name" }]);
      s.line(7, 1, [{ v: 2 }, { f: "VLOOKUP(A7,Keepers!A2:B4,2,FALSE)", v: now ? { error: "#N/A" } : "Ada Quill" }]);
      s.chart = { title: "Cones", from: [now ? 0 : 6, 0], to: [now ? 3 : 12, 3], series: [{ name: "'Kiln log 2'!B1", cat: "'Kiln log 2'!A2:A3", val: "'Kiln log 2'!B2:B3" }], cache: [{ cat: ["North", "Shed"], val: [12, 9] }] };
      return s;
    };
    const keepers = (...names: readonly string[]): XSheet => {
      const s = new XSheet("Keepers");
      s.line(1, 1, [{ v: "No" }, { v: "Name" }]);
      names.forEach((v, k) => s.line(k + 2, 1, [{ v: k + 5 - names.length }, { v }]));
      return s;
    };
    const said = await findings(book(firing(true), keepers("Bo Marsh", "Cy Hale")), book(firing(false), keepers("Ada Quill", "Bo Marsh", "Cy Hale")));
    expect(said).toEqual([
      '- sheet "Kiln log 2", B7: shows #N/A in place of a value, as the change took the row it looks up out of sheet "Keepers". No row of that name stayed for 2 in A7 ("2 | Ada Quill"): have the formula show words there, as =IFNA(…, "not on the list").',
      '- sheet "Kiln log 2", D2: shows #DIV/0! in place of a value, as \'Kiln log 2\'!C2 is empty. Fill \'Kiln log 2\'!C2, or mend the formula of D2, `=B2/C2`.',
      '- sheet "Kiln log 2", E2: shows ###, not its value. Width 10 shows it (it is 4): set that width on E.',
      '- sheet "Kiln log 2", A3: shows its text cut off by the next cell. Width 27 shows it whole (it is 11): set that width on A, or wrap it.',
      '- sheet "Kiln log 2", chart 1 "Cones": it is drawn over 8 filled cells in A1:C3, its own figures among them. Move it clear of them: at G1 nothing stands.',
    ]);
  });

  it("says of a workbook that no change reached that it is the same, and refuses to weigh it against another kind of file", async () => {
    const old = book(pots());
    const same = book(pots());
    copyFileSync(old, same);
    expect(await ao("check", same, "--against", old)).toEqual({ exit: 0, text: "Glazes.xlsx against Glazes.xlsx: the two files are the same, so there is no change to check." });
    expect((await ao("check", same, "--against", old.replace(/xlsx$/u, "csv"))).exit).toBe(2);
  });

  it("names the cells left empty in a new row of a list whose other rows hold them, and none where the row is a note", async () => {
    const list = (...rows: (readonly (string | number | null)[])[]): string => {
      const s = new XSheet("Glazes");
      s.cols.push({ min: 1, max: 4, width: 14 });
      s.line(1, 1, ["Glaze", "Sold", "Price", "Shelf"].map((v) => ({ v })));
      for (const [k, row] of rows.entries()) s.line(k + 2, 1, row.map((v) => (v === null ? null : { v })));
      return book(s);
    };
    const rows = [["Celadon", 10, 6, "A"], ["Tenmoku", 20, 6, "A"], ["Shino", 30, 7, "B"], ["Raku", 14, 9, "B"], ["Slip", 8, 5, "C"]];
    const old = list(...rows);
    expect(await findings(list(...rows.slice(0, 3), ["Ash", 12, null, "C"], ...rows.slice(3)), old)).toEqual([
      '- sheet "Glazes", C5 ("Ash"): empty in a new row, where every row round it holds something. Fill it in only where the request or the file gives the words; else leave it empty and name it in your reply. Never make one up.',
    ]);
    expect(await findings(list(...rows.slice(0, 3), ["Ash", 12, 8, "C"], ...rows.slice(3)), old)).toEqual([]);
    expect(await findings(list(...rows.slice(0, 3), ["Fired in the new kiln:", null, null, null], ...rows.slice(3)), old)).toEqual([]);
    const gaps = [...rows, ["Lime", 9, 4, null]];
    expect(await findings(list(...gaps.toSorted((a, b) => Number(a[1]) - Number(b[1]))), list(...gaps))).toEqual([]);
  });

  it("asks nobody for the kind of a balance brought forward", async () => {
    const list = (...rows: (readonly (string | number | null)[])[]): string => {
      const s = new XSheet("Till");
      s.cols.push({ min: 1, max: 4, width: 18 });
      s.line(1, 1, ["Day", "Kind", "For", "Amount"].map((v) => ({ v })));
      for (const [k, row] of rows.entries()) s.line(k + 2, 1, row.map((v) => (v === null ? null : { v })));
      return book(s);
    };
    const paid = [["Mon", "Glaze", "Two tubs", 14], ["Tue", "Clay", "Ten bags", 90], ["Wed", "Gas", "One bottle", 41], ["Thu", "Clay", "Two bags", 18], ["Fri", "Glaze", "One tub", 7]];
    expect(await findings(list(["Sun", null, "Opening balance", 250], ...paid), list(...paid))).toEqual([]);
    expect(await findings(list(["Sun", null, "One shelf", 25], ...paid), list(...paid))).toEqual([
      '- sheet "Till", B2 ("Sun"): empty in a new row, where every row round it holds something. Fill it in only where the request or the file gives the words; else leave it empty and name it in your reply. Never make one up.',
    ]);
  });

  it("gives a new row the formulas its list reckons by, of the rows over it where those under it moved without theirs", async () => {
    const list = (...rows: (readonly [string, number, number, string | null])[]): string => {
      const s = new XSheet("Glazes");
      s.cols.push({ min: 1, max: 4, width: 14 });
      s.line(1, 1, ["Glaze", "Sold", "Price", "Takings"].map((v) => ({ v })));
      for (const [k, [glaze, sold, price, f]] of rows.entries()) s.line(k + 2, 1, [{ v: glaze }, { v: sold }, { v: price }, f === null ? null : { f, v: sold * price }]);
      return book(s);
    };
    const pots = [["Celadon", 10, 6], ["Tenmoku", 20, 6], ["Shino", 30, 7], ["Raku", 14, 9], ["Slip", 8, 5], ["Lime", 9, 4]] as const;
    const old = list(...pots.map((p, k) => [...p, `B${k + 2}*C${k + 2}`] as const));
    const put = (by: number): string => list(...pots.slice(0, 2).map((p, k) => [...p, `B${k + 2}*C${k + 2}`] as const), ["Ash", 12, 8, null], ...pots.slice(2).map((p, k) => [...p, `B${k + 4 + by}*C${k + 4 + by}`] as const));
    const line = '- sheet "Glazes", D4 ("Ash"): empty in a new row, where every row round it has a formula. Give it the formula of the rows round it, D4 `=B4*C4`.';
    expect(await findings(put(1), old)).toEqual([line]);
    expect(await findings(put(0), old)).toContain(line);
  });

  it("does not ask for a lookup in a new row that has nothing to look up yet, only for what it looks up", async () => {
    const list = (...rows: (readonly [string, string | null, number, boolean])[]): string => {
      const s = new XSheet("Glazes");
      s.cols.push({ min: 1, max: 4, width: 14 }, { min: 7, max: 8, width: 14 });
      const prices: readonly (readonly [string, number])[] = [["P1", 6], ["P2", 7], ["P3", 9]];
      s.line(1, 1, ["Glaze", "Price code", "Sold", "Price"].map((v) => ({ v })));
      for (const [k, [glaze, code, sold, looked]] of rows.entries()) {
        const price = prices.find(([p]) => p === code)?.[1] ?? 0;
        s.line(k + 2, 1, [{ v: glaze }, code === null ? null : { v: code }, { v: sold }, looked ? { f: `VLOOKUP(B${k + 2},$G$2:$H$4,2,FALSE)`, v: price } : null]);
      }
      for (const [k, [code, price]] of prices.entries()) s.line(k + 2, 7, [{ v: code }, { v: price }]);
      return book(s);
    };
    const pots = [["Celadon", "P1", 10, true], ["Tenmoku", "P1", 20, true], ["Shino", "P2", 30, true], ["Raku", "P3", 14, true], ["Slip", "P2", 8, true]] as const;
    const old = list(...pots);
    const adding = (ash: readonly [string, string | null, number, boolean]): string => list(...pots, ash);
    const formula = expect.stringContaining("Give it the formula of the rows round it, D7 `=VLOOKUP(B7,$G$2:$H$4,2,FALSE)`");
    expect(await findings(adding(["Ash", "P3", 12, false]), old)).toContainEqual(formula);
    const none = await findings(adding(["Ash", null, 12, false]), old);
    expect(none).not.toContainEqual(formula);
    expect(none).toContainEqual(expect.stringContaining('B7 ("Ash"): empty in a new row'));
    expect(await findings(adding(["Ash", "TBC", 12, false]), old)).not.toContainEqual(formula);
  });

  it("asks for no cost of a price that a new row has nothing to look up by yet, and names no formula of another cell", async () => {
    const list = (...rows: (readonly [string, string | null, number, boolean])[]): string => {
      const s = new XSheet("Glazes");
      s.cols.push({ min: 1, max: 5, width: 14 }, { min: 7, max: 8, width: 14 });
      const prices: readonly (readonly [string, number])[] = [["P1", 6], ["P2", 7], ["P3", 9]];
      s.line(1, 1, ["Glaze", "Price code", "Sold", "Price", "Takings"].map((v) => ({ v })));
      for (const [k, [glaze, code, sold, reckoned]] of rows.entries()) {
        const price = prices.find(([p]) => p === code)?.[1] ?? 0;
        s.line(k + 2, 1, [{ v: glaze }, code === null ? null : { v: code }, { v: sold }, ...(reckoned ? [{ f: `VLOOKUP(B${k + 2},$G$2:$H$4,2,FALSE)`, v: price }, { f: `C${k + 2}*D${k + 2}`, v: sold * price }] : [null, null])]);
      }
      for (const [k, [code, price]] of prices.entries()) s.line(k + 2, 7, [{ v: code }, { v: price }]);
      return book(s);
    };
    const pots = [["Celadon", "P1", 10, true], ["Tenmoku", "P1", 20, true], ["Shino", "P2", 30, true], ["Raku", "P3", 14, true], ["Slip", "P2", 8, true]] as const;
    const old = list(...pots);
    // One key put together from two cells, neither of which stands in the list alone.
    const joined = (...rows: readonly (readonly [string, string, boolean])[]): string => {
      const s = new XSheet("Glazes");
      s.cols.push({ min: 1, max: 5, width: 14 }, { min: 7, max: 8, width: 14 });
      s.line(1, 1, ["Kiln", "Glaze", "Shelf", "Price"].map((v) => ({ v })));
      for (const [k, [kiln, glaze, looked]] of rows.entries()) s.line(k + 2, 1, [{ v: kiln }, { v: glaze }, { v: k + 3 }, looked ? { f: `VLOOKUP(A${k + 2}&B${k + 2},$G$2:$H$4,2,FALSE)`, v: 6 } : null]);
      for (const [k, code] of ["EastAsh", "WestAsh", "EastLime"].entries()) s.line(k + 2, 7, [{ v: code }, { v: 6 + k }]);
      return book(s);
    };
    const fired = [["East", "Ash", true], ["West", "Ash", true], ["East", "Lime", true], ["East", "Ash", true], ["West", "Ash", true]] as const;
    expect((await findings(joined(...fired, ["East", "Lime", false]), joined(...fired))).filter((l) => l.includes("empty in a new row"))).toEqual([expect.stringContaining("D7 `=VLOOKUP(A7&B7,$G$2:$H$4,2,FALSE)`")]);
    const blank = async (now: string): Promise<string[]> => (await findings(now, old)).filter((l) => l.includes("empty in a new row"));
    expect(await blank(list(...pots, ["Ash", "TBC", 12, false]))).toEqual([]);
    // No list of prices has "New": its formula would find nothing, and somebody has to know the price.
    expect(await blank(list(...pots, ["Ash", "New", 12, false]))).toEqual(['- sheet "Glazes", D7 ("Ash"): empty in a new row, where every row round it holds something. Fill it in only where the request or the file gives the words; else leave it empty and name it in your reply. Never make one up.']);
    expect(await blank(list(...pots, ["Ash", "P3", 12, false]))).toEqual([expect.stringContaining('D7 and E7 ("Ash"): empty in a new row')]);
  });

  it("takes a label with its one value over or under a list for no row of it, and names the cells of a new row that is one", async () => {
    const list = (over: readonly XCell[] | null, ...under: readonly XCell[][]): string => {
      const s = new XSheet("Kiln");
      s.cols.push({ min: 1, max: 4, width: 16 });
      if (over !== null) s.line(1, 1, over);
      const rows: XCell[][] = [["Glaze", "Sold", "Price", "Shelf"], ["Celadon", 10, 6, "A"], ["Tenmoku", 20, 6, "A"], ["Shino", 30, 7, "B"], ["Raku", 14, 9, "B"], ["Slip", 8, 5, "C"]].map((row) => row.map((v) => ({ v })));
      for (const [k, row] of [...rows, ...under].entries()) s.line(k + 2, 1, row);
      return book(s);
    };
    const [today, ash, lime] = [[{ v: "Today" }, { v: 46379, s: { numFmt: "d mmm yyyy" } }], [{ v: "Ash" }, { v: 12 }], [{ v: "Lime" }, { v: 9 }]];
    const old = list(null);
    expect(await findings(list(today), old)).toEqual([]);
    expect(await findings(list(null, today), old)).toEqual([]);
    expect(await findings(list(null, ash, lime), old)).toEqual([expect.stringContaining('C8 and D8 ("Ash"); C9 and D9 ("Lime"): empty in new rows')]);
    expect(await findings(list(null, [...ash, {}, { v: "C" }]), old)).toEqual([expect.stringContaining('C8 ("Ash"): empty in a new row')]);
  });

  it("leaves cells empty that a new row has no use for: a credit's debit, a total's code, one whose note says what is open", async () => {
    const till = (...rows: XCell[][]): string => {
      const s = new XSheet("Till");
      s.line(1, 1, ["Code", "What", "In", "Out", "Net"].map((v) => ({ v })));
      for (const [k, row] of rows.entries()) s.line(k + 2, 1, [...row, { f: `C${k + 2}-D${k + 2}`, v: Number(row[2]?.v ?? 0) - Number(row[3]?.v ?? 0) }].slice(0, 5));
      if (rows.length === 7) s.put(9, 5, { f: "SUM(E2:E8)", v: 88 });
      if (rows.length === 7) s.notes.push({ ref: "A7", author: "Till", text: "Code still to come from the bank" });
      return book(s);
    };
    const row = (code: string | undefined, what: string, paid?: number, out?: number): XCell[] => [{ ...(code === undefined ? {} : { v: code }) }, { v: what }, paid === undefined ? {} : { v: paid }, out === undefined ? {} : { v: out }];
    const rows = ["Bowls", "Cups", "Jugs", "Tiles", "Lids"].map((what, k) => row(`K${k + 1}`, what, 20 + k));
    const more = [...rows.slice(0, 4), row("K6", "Clay", undefined, 22), row(undefined, "Glaze", 0), ...rows.slice(4)];
    expect(await findings(till(...more), till(...rows))).toEqual([]);
  });
});
