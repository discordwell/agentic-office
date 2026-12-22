// A table's line names rows as the lines under it stand once the save is done: `cell fills` and `cell text` typed
// beside a row put in, taken out or moved count the new rows and leave out those gone, so a banded table takes its row
// and its bands in one save. Entries left as they stood mean the rows they stood for.
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { banded, bands, byRow, DEEP, edited, fills, HEAD, NEW, PALE, ROW } from "./testing/banded-table.ts";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies } from "./testing/files.ts";
import { bodyRows } from "./testing/state-table.ts";

afterEach(removeCopies);

const same = (l: string): string => l;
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
