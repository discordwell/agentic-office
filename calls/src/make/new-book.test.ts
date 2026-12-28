// make, a workbook of rows and a new deck: read back as any program reads them.
import { DEFAULT_LIMITS, openPackage, pptxStarter } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { readWorkbook, renderNumber } from "@agentic-office/service/core/sml";
import { expect, test } from "vitest";
import { make, type BookNew, type MadeBase } from "../index.ts";
import { deckOf, partsOf, textBox } from "../testing/deck.ts";
import { partOf } from "../testing/word.ts";

const NOW = new Date("2027-03-02T09:00:00Z");
async function made(ask: Omit<BookNew, "as">): Promise<MadeBase> {
  const r = await make({ as: "workbook", now: NOW, ...ask });
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  return r;
}
/** Each sheet's rows, what each cell holds and what it shows. */
function sheetsOf(file: Uint8Array) {
  const opened = openPackage(file, DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? readWorkbook(opened.doc) : null;
  if (read?.ok !== true) throw new Error("the workbook does not open");
  const { model } = read;
  return model.sheets.map((s) => ({
    name: s.name,
    rows: s.cells.rowNumbers().map((r) =>
      s.cells.row(r).map((c) => {
        const xf = model.styles.xf(c.xf ?? (0 as never));
        const shown = c.input.kind === "empty" ? null : renderNumber(c.input as Parameters<typeof renderNumber>[0], xf?.code ?? "General", false);
        return shown !== null && "shown" in shown ? shown.shown : null;
      }),
    ),
    kinds: s.cells.rowNumbers().map((r) => s.cells.row(r).map((c) => c.input.kind)),
  }));
}

test("rows by their headings and in order become cells of their kinds, shown in the formats asked for", async () => {
  const { file, notes } = await made({
    sheets: [
      { name: "Hires", rows: [{ Boat: "Gig 4", Day: { date: "2027-04-03" }, Code: "0042" }, { Boat: "=A1", Paid: true }] },
      { name: "Fees", columns: ["Boat", { heading: "Fee", format: "#,##0.00", width: 14 }], rows: [["Heron", 1240.5], ["Gig 4", null]] },
      { name: "Bare", rows: [[1, 2], [3]] },
    ],
    author: "Ann Teal",
  });
  const [hires, fees, bare] = sheetsOf(file);
  expect(hires?.rows).toEqual([["Boat", "Day", "Code", "Paid"], ["Gig 4", "4/3/2027", "0042"], ["=A1", "TRUE"]]);
  expect(hires?.kinds[2]).toEqual(["text", "bool"]);
  expect(fees?.rows).toEqual([["Boat", "Fee"], ["Heron", "1,240.50"], ["Gig 4"]]);
  expect(bare?.rows).toEqual([["1", "2"], ["3"]]);
  expect(partOf(file, "/xl/worksheets/sheet2.xml")).toMatch(/<col [^>]*width="14"/u);
  expect(partOf(file, "/xl/worksheets/sheet1.xml")).toContain('state="frozen"');
  expect(partOf(file, "/docProps/core.xml")).toContain("Ann Teal");
  expect(notes).toEqual([]);
});

test("a value, a format, a column and a name that Excel does not take are named by their sheet", async () => {
  const r = await make({
    as: "workbook",
    sheets: [
      { name: "Fees", columns: [{ heading: "Fee", format: '0 "gigs' }], rows: [[1]] },
      { name: "Hires", columns: ["Boat"], rows: [{ Boat: "Heron", Oars: 2 }, [Number.NaN], [{ date: "3 April" }]] },
    ],
  });
  expect(r.ok ? [] : r.refused.map((x) => [x.edit, x.code])).toEqual([[0, "format_unread"], [1, "no_such_column"], [1, "wrong_kind"], [1, "wrong_kind"]]);
  const renamed = await made({ sheets: [{ name: "In/Out", rows: [[1]] }, { name: "in out", rows: [[2]] }] });
  expect(sheetsOf(renamed.file).map((s) => s.name)).toEqual(["In Out", "in out (2)"]);
  expect(renamed.notes.map((n) => [n.code, n.line])).toEqual([["sheet_renamed", "In Out"], ["sheet_renamed", "in out (2)"]]);
});

test("formats that Excel does not read, widths it does not have and words longer than a cell are refused; a fault is a value", async () => {
  const codes = async (column: BookNew["sheets"][number]["columns"]): Promise<string[]> => {
    const r = await make({ as: "workbook", sheets: [{ name: "Fees", ...(column === undefined ? {} : { columns: column }), rows: [[1]] }] });
    return r.ok ? [] : r.refused.map((x) => x.code);
  };
  for (const format of ["0 kg", "#,##0.00 kr", "[foo]0", "0.0E", "TT.MM.JJJJ"]) expect([format, await codes([{ heading: "Fee", format }])]).toEqual([format, ["format_unread"]]);
  for (const format of ['0 "kg"', "[$€-407] #,##0.00;[Red]-#,##0.00", "0.00E+00", "[h]:mm:ss AM/PM", "dddd, d. mmmm yyyy", "General", "_-* #,##0_-;@", "# ?/?", "ggge"]) expect([format, await codes([{ heading: "Fee", format }])]).toEqual([format, format === "ggge" ? ["format_unread"] : []]);
  for (const width of [-5, Number.NaN, 300]) expect(await codes([{ heading: "Fee", width }])).toEqual(["wrong_width"]);
  expect(await codes([{ heading: "K".repeat(40_000) }])).toEqual(["wrong_kind"]);
  const { file } = await made({ sheets: [{ name: "a\u0001b", columns: ["Name", "constructor"], rows: [{ Name: { error: "#N/A" } }] }] });
  expect(sheetsOf(file)).toMatchObject([{ name: "a b", kinds: [["text", "text"], ["error"]] }]);
});

test("a sheet of more rows than a call takes arguments is made", async () => {
  const { file } = await made({ sheets: [{ name: "Tides", rows: Array.from({ length: 130_000 }, (_, k) => [k]) }] });
  expect(partOf(file, "/xl/worksheets/sheet1.xml")).toContain('r="A130000"');
});

test("a deck like one whose slides were drawn by hand has all its layouts under their names, and no sentence of a slide", async () => {
  const words = "Every boat that is hired for a week or more is swept by its crew";
  const plain = (text: string, k: number) => ({ layout: "Title Only" as const, pieces: [{ ...textBox("Head", 0.2, text, { color: { rgb: "FFFFFF" } }) }, { ...textBox("Body", 2 + k / 10, `Berth ${k}`, { size: 28 }) }] });
  const like = deckOf([plain(words, 1), plain("Fees", 2), plain("Berths", 3), plain("Crew", 4), plain(words, 5), plain("Tides", 6)]);
  const r = await make({ as: "deck", like, now: NOW });
  const names = (file: Uint8Array): (string | null)[] => {
    const opened = openPackage(file, DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? readDeck(opened.doc) : null;
    return read?.ok === true ? read.model.masters.flatMap((m) => m.layouts.map((l) => l.name)) : [];
  };
  if (!r.ok) throw new Error(r.refused[0]?.said);
  expect(names(r.file)).toEqual(expect.arrayContaining(names(like)));
  expect([...partsOf(r.file)].filter(([, xml]) => xml.includes(words)).map(([name]) => name)).toEqual([]);
});

test("a deck like another one has its layouts and none of its slides", async () => {
  const like = pptxStarter();
  const r = await make({ as: "deck", like, author: "Tove Berg", now: NOW });
  const opened = r.ok ? openPackage(r.file, DEFAULT_LIMITS, ["presentation"]) : null;
  const read = opened?.ok === true ? readDeck(opened.doc) : null;
  if (!r.ok || read?.ok !== true) throw new Error("the deck does not open");
  expect([read.model.slides.length, read.model.masters[0]?.layouts.length ?? 0]).toEqual([0, 12]);
  expect(partOf(r.file, "/docProps/core.xml")).toContain("Tove Berg");
  const not = await make({ as: "deck", like: new TextEncoder().encode("no deck") });
  expect(not.ok ? "" : not.refused[0]?.code).toBe("look_unreadable");
});
