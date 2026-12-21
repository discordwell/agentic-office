// A save's receipt line for a formula filled down a column says what its cells show once worked out, in short: all
// of them where they show one result, so a formula that marks no row is seen at once; the count of each result
// where there are few; else the first cells' results in their order, and how many cells and other results follow.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A book of six rows of a boat each, saved; then `fill` added to its sheet's file and saved: the receipt line. */
async function filled(boats: readonly string[], fill: string): Promise<string | undefined> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Moorings.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  const rows = boats.map((b, k) => `A${k + 2}: ${k + 1}\nB${k + 2}: ${(k + 1) * 3}\nC${k + 2}: ${b}`);
  writeFileSync(sheet, `A1: Week\nB1: Hours\nC1: Boat\n${rows.join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${fill}\n`);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit).toBe(0);
  return saved.text.split("\n").find((l) => l.includes(" filled with "));
}

const AGAIN = 'D2:D7: =IF(COUNTIF(C$1:C1,C2)>0,"Again","")';

it("says all the filled cells show one empty result", async () => {
  const line = await filled(["K1", "K2", "K3", "K4", "K5", "K6"], AGAIN);
  expect(line).toMatch(
    /D2:D7 filled with =IF\(COUNTIF\(C\$1:C1,C2\)>0,"Again",""\), reading C "Boat", and all 6 show ""$/u,
  );
});

it("counts each result where there are few", async () => {
  const line = await filled(["K1", "K2", "K1", "K4", "K2", "K6"], AGAIN);
  expect(line).toMatch(/, and 4 show "", 2 show "Again"$/u);
});

it("quotes the first cells' results in order and counts the others where there are many", async () => {
  const line = await filled(["K1", "K2", "K3", "K4", "K5", "K6"], "D2:D7: =B2*2");
  expect(line).toMatch(
    /D2:D7 filled with =B2\*2, reading B "Hours", and D2 shows "6", D3 "12", D4 "18" and 3 more cells show 3 other results$/u,
  );
});

it("says one cell shows a result, and names each result where every cell shows its own", async () => {
  const rare = 'D2:D7: =IF(C2="K1","Again",IF(C2="K2","Late",""))';
  expect(await filled(["K1", "K2", "K3", "K4", "K5", "K6"], rare)).toMatch(
    /, and 4 show "", 1 shows "Again", 1 shows "Late"$/u,
  );
  expect(await filled(["K1", "K2", "K3", "K4", "K5", "K6"], "D2:D4: =B2*2")).toMatch(
    /D2:D4 filled with =B2\*2, reading B "Hours", and they show "6", "12" and "18"$/u,
  );
  expect(await filled(["K1", "K2", "K3", "K4", "K5", "K6"], "D2:D5: =B2*2")).toMatch(
    /, and D2 shows "6", D3 "12", D4 "18" and D5 "24"$/u,
  );
});
