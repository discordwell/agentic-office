// A workbook opened, changed in the usual ways and saved: what was asked is there, and every other part is as it was, byte for byte.
import { expect, test } from "vitest";
import { change, check, compare, join, read, type BookEdit } from "../index.ts";
import { partsOf } from "../testing/book.ts";
import { folderSaved } from "../testing/folder.ts";
import { over, related } from "../testing/over.ts";
import { made, rows } from "../testing/sheets.ts";

const OFFICE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const FILE = over(
  made({ Hires: [["Boat", "Hours", "Fee"], ...rows(2, 6, (r) => [`Boat ${r}`, r, { f: `B${r}*10`, v: r * 10 }]), ["All", { f: "SUM(B2:B6)", v: 20 }, { f: "SUM(C2:C6)", v: 200 }]], Tides: [["High", 5.2], ["Low", 1.1]], Crew: [["Ann", 3], ["Bea", 4]] }, (_, tides, crew) => {
    if (tides === undefined || crew === undefined) throw new Error("no sheets");
    tides.chart = { title: "Tides", from: [4, 1], to: [9, 12], series: [{ name: "Tides!$A$1", cat: "Tides!$A$1:$A$2", val: "Tides!$B$1:$B$2" }], cache: [{ cat: ["High", "Low"], val: [5.2, 1.1] }], fill: "4472C4" };
    tides.conditional.push({ sqref: "B1:B2", formula: "B1>5", dxf: "alert" });
    crew.notes.push({ ref: "A2", author: "Bea Lin", text: "on leave" });
  }),
  {
    "/xl/_rels/workbook.xml.rels": related(`<Relationship Id="rIdOwn" Type="${OFFICE}/customXml" Target="../customXml/item1.xml"/>`),
    "/customXml/item1.xml": '<berths xmlns="urn:example:berths"><berth n="4"/></berths>',
  },
);
/** The parts of a file that are not as they were in FILE, new and lost ones too. */
const touched = (file: Uint8Array): string[] => {
  const [was, is] = [partsOf(FILE), partsOf(file)];
  return [...new Set([...was.keys(), ...is.keys()])].filter((name) => was.get(name) !== is.get(name)).toSorted();
};
/** What such changes write: the sheet, the list of words for a new name, and the styles for a new look. */
const OWN = ["/xl/sharedStrings.xml", "/xl/styles.xml", "/xl/worksheets/sheet1.xml"];
const values = async (file: Uint8Array): Promise<Record<string, unknown>> => {
  const r = await read(file);
  if (!r.ok || r.format !== "workbook") throw new Error(JSON.stringify(r));
  return Object.fromEntries(r.cells.map((c) => [`${c.sheet}!${c.cell}`, c.value]));
};

test("cells, a row, a formula, a look and a sum changed through `change` leave every part but their own as it was", async () => {
  const edits: BookEdit[] = [{ cell: "Hires!B3", value: 7 }, { rows: [["Boat 9", 9]], after: "Hires!6:6" }, { cell: "Hires!E2", formula: "B2+1" }, { into: "Hires", part: "looks", text: "A1:C1: bold" }];
  const r = await change(FILE, edits, { author: "Ann Teal", now: new Date("2027-03-02T09:00:00Z") });
  if (!r.ok) throw new Error(JSON.stringify(r));
  expect(touched(r.file)).toEqual(OWN);
  expect(await values(r.file)).toMatchObject({ "Hires!B3": 7, "Hires!C3": 70, "Hires!A7": "Boat 9", "Hires!C7": 90, "Hires!B8": 33, "Hires!C8": 330, "Hires!E2": 3, "Tides!B1": 5.2, "Crew!A2": "Bea" });
});

test("the same changes typed in the folder leave every part but their own as it was, and a save of nothing leaves the file itself", async () => {
  const r = await folderSaved(FILE, {
    "sheets/Hires.md": (l) => l.flatMap((x) => (x.startsWith("6 |") ? [x, "+ | Boat 9 | 9"] : [x.replace(/^3 \| Boat 3 \| 3 /u, "3 | Boat 3 | 7 ")])).concat("E2: =B2+1"),
    "format.md": (l) => l.flatMap((x) => (x === "## Hires" ? [x, "A1:C1: bold"] : [x])),
  });
  expect([r.problems, touched(r.file)]).toEqual([[], OWN]);
  expect(await values(r.file)).toMatchObject({ "Hires!B3": 7, "Hires!C3": 70, "Hires!A7": "Boat 9", "Hires!C7": 90, "Hires!B8": 33, "Hires!C8": 330, "Hires!E2": 3, "Tides!B1": 5.2, "Crew!A2": "Bea" });
  expect(touched((await folderSaved(FILE, {})).file)).toEqual([]);
});

test("each call answers in one shape: what it did where it could, else a code and a sentence for each thing refused", async () => {
  const by = { author: "Ann Teal" };
  const now = await change(FILE, [{ cell: "Hires!B3", value: 7 }], by);
  if (!now.ok) throw new Error(JSON.stringify(now));
  expect(await read(FILE)).toMatchObject({ ok: true, format: "workbook", sheets: [{ name: "Hires" }, { name: "Tides" }, { name: "Crew" }], lines: expect.any(Array), cells: expect.any(Array) });
  expect(now).toMatchObject({ ok: true, format: "workbook", file: expect.any(Uint8Array), changes: expect.any(Array), notes: [] });
  expect(await compare(FILE, now.file)).toMatchObject({ ok: true, format: "workbook", changes: expect.arrayContaining([expect.objectContaining({ line: expect.stringContaining("Hires!") })]) });
  expect(await check(FILE)).toMatchObject({ ok: true, format: "workbook", holds: expect.any(Array) });
  expect(await join({ base: FILE, theirs: now.file, now: FILE }, by)).toMatchObject({ ok: true, format: "workbook", clashes: [], file: expect.any(Uint8Array) });
  const no = { ok: false, refused: [{ code: expect.any(String), said: expect.any(String) }] };
  const bad = FILE.subarray(0, 900);
  for (const r of [await read(bad), await change(bad, [], by), await compare(bad, FILE), await check(bad), await change(FILE, [{ cell: "None!A1", value: 1 }], by)]) expect(r).toMatchObject(no);
});
