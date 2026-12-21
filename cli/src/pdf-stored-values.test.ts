// A workbook drawn as PDF pages shows the values its file stores: an array's, a spill's, and those of functions
// LibreOffice lacks go to it as values in the copy it draws, the file itself unchanged; a cell that still shows an
// error the file does not store is named by the receipt. Seen through a stand-in soffice; pdf-stored-values.harness.ts
// runs the real one.
import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { modelOf } from "./xlsx/layout.ts";
import { cannedSoffice, removeCanned } from "./testing/canned-soffice.ts";
import { dowelBook } from "./testing/dowel-book.ts";
import { besides, removeFolders, textPdf } from "./testing/page-files.ts";

afterEach(() => {
  removeFolders();
  removeCanned();
});

type Shown = Readonly<Record<string, string>>;

/** Each cell of the first sheet handed over that holds a formula or a value: "=" and its formula, else its value. */
function handed(bytes: Uint8Array | undefined): Shown {
  const read = modelOf(bytes ?? new Uint8Array());
  if (typeof read === "string") throw new Error(read);
  const cells = read.model.sheets[0]?.cells;
  const out: Record<string, string> = {};
  for (const r of cells?.rowNumbers() ?? [])
    for (const c of cells?.row(r) ?? []) {
      const v = c.cached;
      const value = v === null ? "" : v.kind === "text" ? v.s : v.kind === "number" ? String(v.n) : v.kind === "error" ? v.e : String(v.b);
      out[`${"ABCDEFG"[c.at.col - 1] ?? "?"}${c.at.row}`] = c.formula === null ? value : `=${c.formula.stored}`;
    }
  return out;
}

async function drawn(book: Uint8Array, answers: readonly Uint8Array[]) {
  const office = cannedSoffice(answers);
  const path = besides({ "dowels.xlsx": book })["dowels.xlsx"] ?? "";
  const said = await runAo(["new", join(dirname(path), "dowels.pdf"), "--from", path], office.env);
  expect(said.exit).toBe(0);
  expect(new Uint8Array(readFileSync(path))).toEqual(book);
  const receipt = said.text.split(".ao/ holds the PDF as text")[0] ?? "";
  return { receipt, sent: office.sent() };
}

/** Texts at places of a page: down in steps of 20 pt, across in steps of 90. */
const grid = (rows: readonly (readonly string[])[]): Uint8Array =>
  textPdf([
    {
      lines: [],
      draw: rows
        .flatMap((row, r) =>
          row.map((t, c) => (t === "" ? "" : `BT /F1 11 Tf ${72 + c * 90} ${700 - r * 20} Td (${t}) Tj ET`)),
        )
        .join("\n"),
    },
  ]);

it("hands LibreOffice the stored values of arrays, spills and functions it lacks, and names the cells left in error", async () => {
  const r = await drawn(dowelBook(), [
    grid([
      ["part", "count"],
      ["spindle", "120"],
      ["absent", "#N/A"],
      ["sought", "#NAME?"],
      ["twice", "#NAME?"],
      ["sum", "440"],
    ]),
  ]);
  const cells = handed(r.sent[0]);
  expect(cells).toMatchObject({
    D2: "spindle",
    E2: "120",
    D3: "washer",
    E3: "200",
    G2: "41",
    G5: "164",
    B7: "spindlecotter",
    B8: "#N/A",
    B9: '=_xlfn.XLOOKUP("washer",A2:A5,B2:B5)',
    B10: "=B9*2",
    B11: "=SUM(B2:B5)",
  });
  expect(r.receipt).toContain('Drawn as an error where the file stores no such value: #NAME? in B9 and B10 of "Dowels"');
}, 60_000);

it("draws once more, from the stored value, a cell drawn as an error the file does not store", async () => {
  const s = new XSheet("Dowels");
  s.line(1, 1, [{ v: "sum" }, { f: "SUM(C1:C2)", v: 17 }, { v: 9 }]);
  s.line(2, 1, [{ v: "half" }, { f: "B1/2", v: 8.5 }, { v: 8 }]);
  const book = writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false });
  const r = await drawn(book, [
    grid([
      ["sum", "17", "9"],
      ["half", "Err:504", "8"],
    ]),
    grid([
      ["sum", "17", "9"],
      ["half", "8.5", "8"],
    ]),
  ]);
  expect(r.sent.length).toBe(2);
  expect(handed(r.sent[1])).toEqual({ A1: "sum", B1: "=SUM(C1:C2)", C1: "9", A2: "half", B2: "8.5", C2: "8" });
  expect(r.receipt).not.toContain("Drawn as an error");
}, 60_000);

it("gives the cells of a shared formula their own where the first is handed over as its value", async () => {
  const s = new XSheet("Dowels");
  const lookup = '_xlfn.XLOOKUP(A1,"a","b")';
  s.line(1, 1, [{ v: "washer" }, { f: lookup, v: 3, store: { kind: "shared", si: 0, ref: "B1:B2" } }]);
  s.line(2, 1, [{ v: "cotter" }, { f: "", store: { kind: "shared", si: 0, ref: null } }]);
  const r = await drawn(writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false }), [grid([["washer", "3"]])]);
  expect(handed(r.sent[0])).toEqual({ A1: "washer", B1: "3", A2: "cotter", B2: '=_xlfn.XLOOKUP(A2,"a","b")' });
}, 60_000);
