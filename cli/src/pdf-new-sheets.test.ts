// A workbook drawn as PDF pages, seen through a converter that keeps the copy it is handed and answers with pages
// bookmarked a sheet each, as LibreOffice's are: the copy prints the visible sheets or the ones named, each one
// page wide unless asked as set; each sheet's pages are counted by its bookmark; hidden and empty sheets and
// formulas with no stored value are told; a sheet the workbook lacks is refused before anything is drawn.
import { describe, expect, it } from "vitest";
import type { ConvertInput, OfficeConverter } from "@agentic-office/contracts/render";
import type { PrintSettings } from "@agentic-office/types";
import { drawSource } from "@agentic-office/service/print";
import { modelOf } from "@agentic-office/service/folder/xlsx";
import { textPdf } from "./testing/page-files.ts";
import { soundingsBook } from "./testing/print-sources.ts";

/** Four pages, "Tally" on the first, "Soundings" on the next two, "Gaskets" on the last, each sheet bookmarked. */
const drawing = (): Uint8Array => {
  const marks: [string, number][] = [
    ["Tally", 3],
    ["Soundings", 4],
    ["Gaskets", 6],
  ];
  return textPdf(
    [1, 2, 3, 4].map((n) => ({ lines: [`page ${n}`] })),
    " /Outlines 12 0 R",
    [
      "<< /Type /Outlines /First 13 0 R /Last 15 0 R /Count 3 >>",
      ...marks.map(
        ([title, page], k) =>
          `<< /Title (${title}) /Parent 12 0 R${k < 2 ? ` /Next ${14 + k} 0 R` : ""} /A << /S /GoTo /D [${page} 0 R /XYZ 0 792 0] >> >>`,
      ),
    ],
  );
};

function keeping(): { converter: OfficeConverter; given: ConvertInput[] } {
  const given: ConvertInput[] = [];
  const converter: OfficeConverter = {
    convert: (input, target) => {
      given.push(input);
      return Promise.resolve({ ok: true, target, pdf: drawing() });
    },
  };
  return { converter, given };
}

const book = { name: "book.xlsx", bytes: soundingsBook() };
const asked = (sheets: string[] | null, asSet = false): PrintSettings => ({ kind: "workbook", sheets, asSet });

/** The copy's sheets: each one's state and whether it prints one page wide. */
function copied(bytes: Uint8Array | undefined): Record<string, string> {
  const opened = modelOf(bytes ?? new Uint8Array());
  if (typeof opened === "string") throw new Error(opened);
  return Object.fromEntries(
    opened.model.sheets.map((s) => [s.name, `${s.state}${s.print.fitWidth ? ", one page wide" : ""}`]),
  );
}

describe("a workbook drawn as pages", () => {
  it("prints its visible sheets, each one page wide, says the one that shrank to it, and counts each sheet's pages by its bookmark", async () => {
    const { converter, given } = keeping();
    const before = Uint8Array.from(book.bytes);
    const r = await drawSource(book, asked(null), converter, 5_000);
    if (!r.ok) throw new Error(r.detail);
    expect(copied(given[0]?.bytes)).toEqual({
      Tally: "visible, one page wide",
      Soundings: "visible, one page wide",
      Shim: "hidden",
      Grommets: "visible, one page wide",
      Gaskets: "visible, one page wide",
    });
    const f = r.drawn.facts;
    if (f.kind !== "workbook") throw new Error(f.kind);
    expect(f.sheets.map((s) => [s.name, s.pages, s.fitted !== null])).toEqual([
      ["Tally", 1, false],
      ["Soundings", 2, true],
      ["Gaskets", 1, false],
    ]);
    expect(f.sheets[1]?.fitted).toBeGreaterThan(20);
    expect(f.sheets[1]?.fitted).toBeLessThan(100);
    expect(f.hidden).toEqual(["Shim"]);
    expect(f.empty).toEqual(["Grommets"]);
    expect(f.unstored).toEqual([{ sheet: "Gaskets", cells: ["C2", "C3"], functions: ["XLOOKUP", "SUM"] }]);
    expect(book.bytes).toEqual(before);
  });

  it("keeps the file's own scale as set", async () => {
    const { converter, given } = keeping();
    const r = await drawSource(book, asked(null, true), converter, 5_000);
    if (!r.ok) throw new Error(r.detail);
    expect(copied(given[0]?.bytes)["Soundings"]).toBe("visible");
    expect(r.drawn.facts.kind === "workbook" && r.drawn.facts.sheets.every((s) => s.fitted === null)).toBe(
      true,
    );
  });

  it("prints only the sheets named, a hidden one too, and leaves no sheet told as hidden", async () => {
    const { converter, given } = keeping();
    const r = await drawSource(book, asked(["shim", "Soundings"]), converter, 5_000);
    if (!r.ok) throw new Error(r.detail);
    expect(copied(given[0]?.bytes)).toEqual({
      Tally: "hidden",
      Soundings: "visible, one page wide",
      Shim: "visible, one page wide",
      Grommets: "hidden",
      Gaskets: "hidden",
    });
    expect(r.drawn.facts.kind === "workbook" && r.drawn.facts.hidden).toEqual([]);
  });

  it("refuses a sheet the workbook does not hold, naming its sheets, before anything is drawn", async () => {
    const { converter, given } = keeping();
    const r = await drawSource(book, asked(["Bolts"]), converter, 5_000);
    expect(r).toEqual({
      ok: false,
      why: "asked",
      detail: 'it has no sheet "Bolts": its sheets are "Tally", "Soundings", "Shim", "Grommets", "Gaskets"',
    });
    expect(given).toEqual([]);
  });
});
