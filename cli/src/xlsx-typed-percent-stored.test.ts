// A typed percentage is stored as the number its digits read with the point moved two places, as Excel stores it:
// 24.6% is 0.246, not 24.6 / 100, which is 0.24600000000000002 in the file.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const TYPED = ["24.6%", "7.3%", "0.1%", "1,234.5%", "(12.5%)", "-0.7%", "57%"];

it("stores each typed percentage as its digits read, a hundredth of them", async () => {
  const file = join(dirname(written("seed.txt", new Uint8Array())), "Hundredths.xlsx");
  expect((await runAo(["new", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Sheet1.md");
  writeFileSync(sheet, `${TYPED.map((t, k) => `C${k + 4}: ${t}`).join("\n")}\n`);
  expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const stored = TYPED.map((_, k) => {
    const i = m.model.sheets[0]?.cells.get(k + 4, 3)?.input;
    return i?.kind === "number" ? String(i.n) : "";
  });
  expect(stored).toEqual(["0.246", "0.073", "0.001", "12.345", "-0.125", "-0.007", "0.57"]);
});
