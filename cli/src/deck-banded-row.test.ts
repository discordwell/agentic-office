// A row added to a table whose rows are filled by turns takes its turn at the end; one put in or taken out among them
// leaves two rows alike side by side, and the receipt gives the table's line that fills them by turns again.
import { afterEach, expect, it } from "vitest";
import { banded, bands, byRow, DEEP, edited, fills, HEAD, PALE, ROW } from "./testing/banded-table.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const same = <T>(x: T): T => x;

it("a row added after the last takes the next of the two fills, and one after it the other", async () => {
  const file = await banded();
  const said = await edited(file, same, (r) => [...r, ROW, "  | Lamp stage | 23 |"]);
  expect(said).toMatch(/row added: "Lock side \| 18", filled F4EFE6, the next of the two fills its rows take by turns$/mu);
  expect(bands(file).slice(-3)).toEqual([`Slip foot ${DEEP}`, `Lock side ${PALE}`, `Lamp stage ${DEEP}`]);
  expect(said).not.toMatch(/no longer go by turns/u);
});

it("a row put among the others keeps every fill, and the line the receipt gives fills them by turns", async () => {
  const file = await banded();
  const said = await edited(file, same, (r) => [...r.slice(0, 3), ROW, ...r.slice(3)]);
  expect(bands(file)).toEqual([`Tarn quay ${PALE}`, `Mole end ${DEEP}`, `Lock side ${DEEP}`, `Weir steps ${PALE}`, `Slip foot ${DEEP}`]);
  const line = /to fill its rows by turns again, write `cell fills ([^`]+)` on the table's line/u.exec(said)?.[1] ?? "";
  expect(line).toBe(byRow(HEAD, PALE, DEEP, PALE, DEEP, PALE));
  const again = await edited(file, fills(line), same);
  expect(again).not.toMatch(/not written|by turns/iu);
  expect(bands(file).map((r) => r.slice(-6))).toEqual([PALE, DEEP, PALE, DEEP, PALE]);
});

it("a row deleted from among them says the same line, less its row", async () => {
  const file = await banded();
  const said = await edited(file, same, (r) => [...r.slice(0, 2), ...r.slice(3)]);
  expect(said).toContain(`write \`cell fills ${byRow(HEAD, PALE, DEEP, PALE)}\` on the table's line`);
});
