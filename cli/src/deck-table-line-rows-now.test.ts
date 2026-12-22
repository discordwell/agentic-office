// A table's line names rows as the lines under it stand once the save is done: `cell fills` and `cell text` typed
// beside a row put in, taken out or moved count the new rows and leave out those gone, so a banded table takes its row
// and its bands in one save. Entries left as they stood mean the rows they stood for.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bodyRows } from "./testing/state-table.ts";

afterEach(removeCopies);

const [HEAD, PALE, DEEP, NEW] = ["1F3B57", "F4EFE6", "D9E4EC", "C7D9B0"];
/** `row 1 X, row 2 Y`, a row each. */
const byRow = (...colours: readonly (string | undefined)[]): string => colours.map((c, i) => `row ${i + 1} ${c}`).join(", ");
const ROWS = ["Quay | Coils", "Tarn quay | 12", "Mole end | 7", "Weir steps | 31", "Slip foot | 5"];

/** A deck whose slide 2 holds a table of quays under a filled header, its rows in two bands by turns. */
async function banded(facts = `cell fills ${byRow(HEAD, PALE, DEEP, PALE, DEEP)}`, rows: readonly string[] = ROWS): Promise<string> {
  const file = written("Quays.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  const lines = [`# slide · layout "${layout}"`, "title: coils by quay", `content: table · ${facts}`, ...rows.map((r) => `  | ${r} |`), ""];
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), lines.join("\n"));
  expect((await ao("save", file)).text).not.toMatch(/not written/iu);
  return file;
}

/** Slide 2's table with its line put to `line` and its rows' lines to `rows`, saved; the receipt. */
async function edited(file: string, line: (l: string) => string, rows: (r: string[]) => string[]): Promise<string> {
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const own = lines.filter((l) => /^ {2}\| /u.test(l));
  const from = lines.indexOf(own[0] ?? "");
  const before = lines.slice(0, from).map((l) => (l.includes(" content · table ") ? line(l) : l));
  writeFileSync(path, [...before, ...rows(own), ...lines.slice(from + own.length)].join("\n"));
  return (await ao("save", file)).text;
}

const fills = (to: string) => (l: string) => l.replace(/cell fills [^·]*?(?= ·|$)/u, `cell fills ${to}`);
const same = (l: string): string => l;
const ROW = "  | Lock side | 18 |";
const fillOf = (cell: string): string | undefined => / ([0-9A-F]{6})$/u.exec(cell)?.[1];
/** Each body row's first cell with its fill, `Tarn quay F4EFE6`, or the whole row where its cells' fills differ. */
const bands = (file: string): string[] =>
  bodyRows(file, 2).map((r) => {
    const [a = "", b = ""] = r.split(" | ");
    return fillOf(a) === fillOf(b) ? a : r;
  });

describe("a row's number on a table's line", () => {
  it("names the row the same save adds at the end", async () => {
    const file = await banded();
    const said = await edited(file, fills(byRow(HEAD, PALE, DEEP, PALE, DEEP, NEW)), (r) => [...r, ROW]);
    expect(said).not.toMatch(/not written/iu);
    expect(said).toMatch(/row added: "Lock side \| 18", filled C7D9B0$/mu);
    expect(bands(file)).toEqual([`Tarn quay ${PALE}`, `Mole end ${DEEP}`, `Weir steps ${PALE}`, `Slip foot ${DEEP}`, `Lock side ${NEW}`]);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("counts a row put among the others, so the bands typed for all of them stand by turns", async () => {
    const file = await banded();
    const said = await edited(file, fills(byRow(HEAD, PALE, DEEP, PALE, DEEP, PALE)), (r) => [...r.slice(0, 3), ROW, ...r.slice(3)]);
    expect(said).not.toMatch(/not written/iu);
    expect(bands(file)).toEqual([`Tarn quay ${PALE}`, `Mole end ${DEEP}`, `Lock side ${PALE}`, `Weir steps ${DEEP}`, `Slip foot ${PALE}`]);
  });

  it("leaves out a row the save deletes", async () => {
    const file = await banded();
    const said = await edited(file, fills(byRow(HEAD, PALE, DEEP, PALE)), (r) => [...r.slice(0, 2), ...r.slice(3)]);
    expect(said).not.toMatch(/not written/iu);
    expect(bands(file)).toEqual([`Tarn quay ${PALE}`, `Weir steps ${DEEP}`, `Slip foot ${PALE}`]);
  });

  it("counts the rows in the order their lines are put", async () => {
    const file = await banded();
    const said = await edited(file, fills(byRow(HEAD, PALE, DEEP, PALE, NEW)), (r) => [r[0] ?? "", r[3] ?? "", r[1] ?? "", r[2] ?? "", r[4] ?? ""]);
    expect(said).not.toMatch(/not written/iu);
    expect(bands(file)).toEqual([`Weir steps ${PALE}`, `Tarn quay ${DEEP}`, `Mole end ${PALE}`, `Slip foot ${NEW}`]);
  });

  it("gives the new row alone its colour where the other entries stay as they stood", async () => {
    const file = await banded(`cell fills ${byRow(HEAD, PALE)}, row 4 ${DEEP}, row 5 ${DEEP}`);
    const said = await edited(file, fills(`${byRow(HEAD, PALE, NEW)}, row 4 ${DEEP}, row 5 ${DEEP}`), (r) => [...r.slice(0, 2), ROW, ...r.slice(2)]);
    expect(said).not.toMatch(/not written/iu);
    expect(bands(file)).toEqual([`Tarn quay ${PALE}`, `Lock side ${NEW}`, "Mole end", `Weir steps ${DEEP}`, `Slip foot ${DEEP}`]);
  });

  it("sets the words of the new row alone, where the line names no other's", async () => {
    const file = await banded();
    const said = await edited(file, (l) => `${l} · cell text row 6 0B5345`, (r) => [...r, ROW]);
    expect(said).not.toMatch(/not written/iu);
    expect(bodyRows(file, 2).map((r) => r.replace(/ [0-9A-F]{6}(?= |$)(?<! on [0-9A-F]{6})/gu, ""))).toEqual([
      "Tarn quay | 12",
      "Mole end | 7",
      "Weir steps | 31",
      "Slip foot | 5",
      "Lock side on 0B5345 | 18 on 0B5345",
    ]);
  });

  it("names the cells of a column the save adds, beside a width for each", async () => {
    const file = await banded();
    const line = (l: string): string => fills(byRow(HEAD, NEW, DEEP, PALE, DEEP))(l).replace(/widths [\d., ]+ in/u, "widths 4.00, 3.00, 3.00 in");
    const said = await edited(file, line, (r) => r.map((x, i) => `${x} ${["Reels", "3", "1", "9", "2"][i] ?? ""} |`));
    expect(said).not.toMatch(/not written/iu);
    expect(bodyRows(file, 2)[0]).toBe(`Tarn quay ${NEW} | 12 ${NEW} | 3 ${NEW}`);
    expect(readFileSync(slidePath(file, 2), "utf8")).toContain("widths 4.00, 3.00, 3.00 in");
  });

  it("past the rows the lines hold is refused with how many they are", async () => {
    const file = await banded();
    const said = await edited(file, fills(byRow(HEAD, PALE, DEEP, PALE, DEEP, PALE, DEEP)), (r) => [...r, ROW]);
    expect(said).toMatch(/not written: row 7 is no row of \{[a-z0-9]+\}, which has 6 by the lines under it$/mu);
    expect(bands(file).at(-1)).toBe(`Lock side ${PALE}`);
  });
});

it("a table's line left as it was asks nothing of the rows, whatever row the save puts among them", async () => {
  const file = await banded();
  const said = await edited(file, same, (r) => [...r.slice(0, 3), ROW, ...r.slice(3)]);
  expect(said).toMatch(/^Saved Quays\.pptx: 1 change written\./u);
  expect(bands(file).filter((r) => !r.startsWith("Lock"))).toEqual([`Tarn quay ${PALE}`, `Mole end ${DEEP}`, `Weir steps ${PALE}`, `Slip foot ${DEEP}`]);
});

it("a new row's cell of a column whose words have colours takes its word's, and the rest of the row the line's", async () => {
  const file = await banded(`cell fills ${byRow(HEAD, PALE, DEEP, PALE, DEEP)}`, ["Quay | Rope", "Tarn quay | frayed", "Mole end | sound", "Weir steps | sound", "Slip foot | frayed"]);
  const own = readFileSync(slidePath(file, 2), "utf8").split("\n").flatMap((l) => [...l.matchAll(/\{([a-z0-9]+)\} (frayed|sound) \|/gu)]);
  const chips = own.map((m) => `{${m[1] ?? ""}} ${m[2] === "sound" ? "93C47D" : "E06666"}`).join(", ");
  expect(await edited(file, (l) => fills(`${byRow(HEAD, PALE, DEEP, PALE, DEEP)}, ${chips}`)(l), (r) => r)).not.toMatch(/not written/iu);
  const said = await edited(file, (l) => fills(`${/cell fills ([^·]*?)(?= ·|$)/u.exec(l)?.[1] ?? ""}, row 6 ${PALE}`)(l), (r) => [...r, "  | Lock side | sound |"]);
  expect(said).toMatch(/row added: "Lock side \| sound", filled F4EFE6; "sound" filled 93C47D, as in the row of "Mole end"$/mu);
  expect(bodyRows(file, 2).at(-1)).toBe(`Lock side ${PALE} | sound 93C47D`);
});
