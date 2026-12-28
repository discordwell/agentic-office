// A number typed with a dollar sign, in brackets or with thousands separators, into a cell with no number format,
// takes the built-in format Excel gives that form (ECMA-376 ids 3, 4, 5, 7, 37 and 39), so it shows as typed, and the
// receipt says so; a bare number takes none, and a cell with a number format of its own keeps it.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Coffer": a label in A1, and B9 shown with three decimals, which nothing else sets. */
function coffer(): XSheet {
  const s = new XSheet("Coffer");
  s.line(1, 1, [{ v: "coffer" }]);
  s.line(9, 2, [{ v: 0, s: { numFmt: "0.000" } }]);
  return s;
}

const TYPED = ["$1,500.00", "$1,500", "1,500", "1,500.50", "(1,200)", "(1,200.75)", "1500", "2,250"];

/** The book opened, TYPED written in B2 to B9, saved: the receipt, each cell's stored number and format, the folder. */
async function typed(): Promise<{ receipt: string; stored: string[]; folder: string }> {
  const file = bookFile("Coffer.xlsx", [coffer()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets/Coffer.md");
  const lines = TYPED.map((t, k) => `B${k + 2}: ${t}`);
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").replace(/^B9: .*\n/mu, "").trimEnd()}\n${lines.join("\n")}\n`);
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const stored = TYPED.map((_, k) => {
    const c = s?.cells.get(k + 2, 2);
    const n = c?.input.kind === "number" ? c.input.n : null;
    return `${String(n)} ${m.model.styles.xf(c?.xf ?? (0 as never))?.code ?? "General"}`;
  });
  return { receipt: r.text, stored, folder: readFileSync(sheet, "utf8") };
}

it("gives each form typed the built-in format Excel gives it, and keeps a cell's own", async () => {
  const { stored } = await typed();
  expect(stored).toEqual([
    '1500 "$"#,##0.00_);\\("$"#,##0.00\\)',
    '1500 "$"#,##0_);\\("$"#,##0\\)',
    "1500 #,##0",
    "1500.5 #,##0.00",
    "-1200 #,##0 ;(#,##0)",
    "-1200.75 #,##0.00;(#,##0.00)",
    "1500 General",
    "2250 0.000",
  ]);
});

it("shows each as typed in the folder, and says the formats in the receipt", async () => {
  const { receipt, folder } = await typed();
  for (const [k, t] of TYPED.slice(0, 6).entries()) expect(folder).toMatch(new RegExp(`^B${k + 2}: ${t.replace(/[$().]/gu, "\\$&")} ?$`, "mu"));
  expect(receipt).toContain("Coffer!B4 takes the number format #,##0, as typed, where it had none");
});
