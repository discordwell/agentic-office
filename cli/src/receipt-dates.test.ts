// A date a save writes that the file gives nowhere is named in its receipt, so the agent checks it came from the
// request: in a workbook, a typed cell's words or a note's; in a deck, a slide's words or its speaker notes. A date the
// file gives, in any form ("2 March 2026" for a cell holding 2026-03-02), is not, nor is a thing's number before a
// month ("Unit 15 Dec estimate").
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const HEAD =
  "Dates this save wrote that the file gives nowhere, each to check against the request:";

/** The receipt's lines under its dates heading, up to the next heading. */
function datesSaid(receipt: string): string[] {
  const lines = receipt.split("\n");
  const at = lines.indexOf(HEAD);
  if (at < 0) return [];
  const end = lines.findIndex((l, i) => i > at && !l.startsWith("- "));
  return lines.slice(at + 1, end < 0 ? undefined : end);
}

describe("a workbook save", () => {
  it("names a date its words give that the workbook gives nowhere, and not one it gives", async () => {
    const s = new XSheet("Orders");
    s.line(1, 1, [{ v: "Item" }, { v: "Due" }]);
    s.line(2, 1, [{ v: "Bolts" }, { v: 46083, s: { numFmt: "yyyy-mm-dd" } }]);
    const file = bookFile("Orders.xlsx", [s]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const path = join(`${file}.ao`, "sheets", "Orders.md");
    writeFileSync(
      path,
      `${readFileSync(path, "utf8").trimEnd()}\nC2: Arrives 2 March 2026\nD2: Price agreed in May 2026\n`,
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, dates: datesSaid(saved.text) }).toEqual({
      exit: 0,
      dates: ['- Orders!D2: "May 2026"'],
    });
  });

  it("names a run of such dates down a column on one line, with its count, first and last", async () => {
    const s = new XSheet("Orders");
    s.line(1, 1, [{ v: "Item" }, { v: "Due" }]);
    s.line(2, 1, [{ v: "Bolts" }, { v: 46083, s: { numFmt: "yyyy-mm-dd" } }]);
    const file = bookFile("Orders.xlsx", [s]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const path = join(`${file}.ao`, "sheets", "Orders.md");
    const rows = ["Nuts", "Pins", "Rivets", "Washers"].map(
      (item, k) => `${k + 3} | ${item} | 2026-04-0${k + 1}`,
    );
    writeFileSync(
      path,
      `${readFileSync(path, "utf8").trimEnd()}\n${rows.join("\n")}\nC2: Price agreed in May 2026\n`,
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, dates: datesSaid(saved.text) }).toEqual({
      exit: 0,
      dates: [
        '- Orders!B3:B6: 4 dates, "2026-04-01" to "2026-04-04"',
        '- Orders!C2: "May 2026"',
      ],
    });
  });

  it("reads a month's figure after its name as that figure, not a day or a year", async () => {
    const file = bookFile("Cistern.xlsx", [new XSheet("Cistern")]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const path = join(`${file}.ao`, "sheets", "Cistern.md");
    writeFileSync(
      path,
      `${readFileSync(path, "utf8").trimEnd()}\nA1: Lost by month: November 26.0%, December 29 %, January 34, March 1,250 and April 2400 litres.\nA2: Rain of 4.5 May to be measured again by June 12, and on 3 July.\n`,
    );
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, dates: datesSaid(saved.text) }).toEqual({ exit: 0, dates: ['- Cistern!A2: "June 12"', '- Cistern!A2: "3 July"'] });
  });

  it("reads a number a word like unit or locker names a thing by as that thing's, not a day", async () => {
    const file = bookFile("Cistern.xlsx", [new XSheet("Cistern")]);
    expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
    const path = join(`${file}.ao`, "sheets", "Cistern.md");
    const labels = [
      "A1: Locker 9 Oct ullage, litres",
      "A2: Unit 15 Dec estimate m³",
      "A3: #12 Mar soundings",
      // Rows apart, so each is named on its own line.
      "C1: Gauged 9 Oct",
      "C3: Locker 4, 9 May",
      "C5: Locker 15 Dec 2031 soundings",
    ];
    writeFileSync(path, `${labels.join("\n")}\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    expect({ exit: saved.exit, dates: datesSaid(saved.text) }).toEqual({
      exit: 0,
      dates: ['- Cistern!C1: "9 Oct"', '- Cistern!C3: "9 May"', '- Cistern!C5: "Dec 2031"'],
    });
  });
});

/** One slide whose words give the fair's date, 3 March 2026, with speaker notes. */
const fair = (): Uint8Array =>
  writePptx({
    title: "Lantern fair",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "4472C4",
        accent2: "ED7D31",
        accent3: "A5A5A5",
        accent4: "FFC000",
        accent5: "5B9BD5",
        accent6: "70AD47",
        hlink: "0563C1",
        folHlink: "954F72",
      },
      major: "Calibri Light",
      minor: "Calibri",
    },
    sectionTitleSize: 40,
    slides: [
      {
        layout: "Title Only",
        pieces: [
          {
            kind: "shape",
            name: "Title 1",
            ph: { type: "title", idx: 0 },
            body: { paras: [{ runs: [{ text: "Lantern fair" }] }] },
          },
          {
            kind: "shape",
            name: "TextBox 2",
            box: box(1, 2, 10, 1.5),
            body: { paras: [{ runs: [{ text: "Stalls open on 3 March 2026." }] }] },
          },
        ],
        notes: ["Welcome everyone."],
      },
    ],
    charts: [],
    media: [],
  });

describe("a deck save", () => {
  it("names a date its slide words or notes give that the deck gives nowhere, and not one it gives", async () => {
    const file = written("Fair.pptx", fair());
    await ao("open", file);
    const path = slidePath(file, 1);
    const text = readFileSync(path, "utf8")
      .replace("Stalls open on 3 March 2026.", "Stalls open on March 3, 2026, at noon.")
      .replace(/(Welcome everyone\.)/u, "$1\n  The glazier confirmed the order on 12 May 2026.");
    writeFileSync(path, text);
    const saved = await ao("save", file);
    expect({ dates: datesSaid(saved.text).map((l) => l.replace(/^- slides\/\S+: /u, "")) }).toEqual(
      { dates: ['"12 May 2026"'] },
    );
  });
});
