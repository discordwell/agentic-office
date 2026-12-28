// Digits typed the way people write a phone number, a card or a reference are text, as Excel keeps them: groups set
// off by spaces, a phone number after its +, a leading 0, and more digits than the 15 a number holds. What a person
// types as a number is one. Digits in groups of three, which may be a number written 1 200, are named in the receipt
// with the line that writes the number. Each result is read from the saved file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** A new workbook, `typed` written down column A of its one sheet, saved: what each cell stores, and the receipt. */
async function saved(typed: readonly string[]): Promise<{ stored: unknown[]; receipt: string; folder: string }> {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Ramekin.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(sheet, `${typed.map((t, k) => `A${k + 1}: ${t}`).join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const stored = typed.map((_, k) => {
    const i = m.model.sheets[0]?.cells.get(k + 1, 1)?.input;
    return i?.kind === "text" ? i.s : i?.kind === "number" ? i.n : i?.kind;
  });
  return { stored, receipt: r.text, folder: readFileSync(sheet, "utf8") };
}

const CODES = [
  "+44 1632 960001",
  "1632 960 005",
  "555 0100",
  "4000 1234 5678 9010",
  "4000123456789010",
  "01632 960001",
  "0044 1632 960004",
  "007",
  "+007",
  "+441632960001",
  "(020) 7946 0000",
];

it("stores a phone number, a card and a reference as the text typed, and shows it so in the folder", async () => {
  const { stored, folder, receipt } = await saved(CODES);
  expect(stored).toEqual(CODES);
  for (const c of CODES) expect(folder).toContain(c);
  expect(folder).not.toContain("'");
  expect(receipt).not.toContain("as a number:");
});

it("stores what is typed as a number as one", async () => {
  const { stored } = await saved(["+5", "-12", "20 %", "0.5", "-0.25", "123456789012345", "0.30000000000000004", "1,632,960"]);
  expect(stored).toEqual([5, -12, 0.2, 0.5, -0.25, 123_456_789_012_345, 0.30000000000000004, 1_632_960]);
});

it("names digits in groups of three, stored as text, with the line that writes the number", async () => {
  const { stored, receipt } = await saved(["Tureen", "1 200", "12 500,75"]);
  expect(stored).toEqual(["Tureen", "1 200", "12 500,75"]);
  expect(receipt).toContain("stored as text, so a sum leaves it out: Sheet1!A2 1 200 (as a number: 1,200), Sheet1!A3 12 500,75 (as a number: 12,500.75)");
});
