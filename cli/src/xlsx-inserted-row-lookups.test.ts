// A row put in under a list's last row by a `+ |` line joins what reads the list from its header row down, a name over
// it whole, a lookup's range and the print area, as it joins the ranges of its data rows alone; the filter buttons take
// it by their own line, which the receipt gives.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Rates": eight kinds and their rates in rows 2 to 9 under a header, with filter buttons; sheet "Use" reads them. */
function rates(): string {
  const s = new XSheet("Rates");
  s.line(1, 1, [{ v: "Kind" }, { v: "Rate" }]);
  for (let r = 2; r <= 9; r++) s.line(r, 1, [{ v: `Kind ${r}` }, { v: r * 10 }]);
  s.autoFilter = "A1:B9";
  const use = new XSheet("Use");
  use.line(1, 1, [{ v: "Kind 3" }, { f: "VLOOKUP(A1,Rates!A1:B9,2,FALSE)", v: 30 }]);
  use.line(2, 1, [{ v: "Rows with the header" }, { f: "ROWS(Rate_list)", v: 9 }]);
  const names = [{ name: "Rate_list", formula: "Rates!$A$1:$B$9" }];
  return written("Rates.xlsx", writeXlsx({ title: "Rates", sheets: [s, use], names, date1904: false }));
}

it("a `+ |` row under the last row joins a name and a lookup that read the list with its header", async () => {
  const file = rates();
  await runAo(["open", file], NO_RENDERER);
  const path = join(`${file}.ao`, "sheets/Rates.md");
  writeFileSync(path, readFileSync(path, "utf8").replace(/^(9 \| Kind 9 .*)$/mu, "$1\n+ | Kind 10 | 100"));
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.exit, saved.text).toBe(0);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const [list, use] = m.model.sheets;
  expect(m.model.names.find((n) => n.name === "Rate_list")?.formula).toBe("Rates!$A$1:$B$10");
  expect(use?.cells.get(1, 2)?.formula?.stored).toBe("VLOOKUP(A1,Rates!A1:B10,2,FALSE)");
  expect(use?.cells.get(2, 2)?.cached).toMatchObject({ n: 10 });
  expect(list?.autoFilter).toMatchObject({ top: 1, bottom: 9 });
  expect(saved.text).toContain("`# filter buttons on A1:B10`");
});
