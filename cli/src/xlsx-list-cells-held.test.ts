// The cells a drop-down list reads, written in its line's `(from …)` with no $, are written as the list's own with $,
// as Excel writes a range chosen for one, whether its choices stand before them or not: without $ each cell of the list
// but the first would read a range further down. A list whose own range had no $, one that reads its own row's cells,
// keeps such a range, and a range typed with some $ is written as it is typed.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/**
 * Sheet "Oars": A2:A4 take Ash or Fir, typed into their rule; C2:C4 one of F2:F3, with a third kind in F4; D2:D4 each
 * one of its own row's G and H, with a third in I.
 */
function oars(): XSheet {
  const s = new XSheet("Oars");
  s.line(1, 1, [{ v: "Wood" }, { v: "Pier" }, { v: "Kind" }, { v: "Berth" }]);
  s.line(1, 6, [{ v: "Kinds" }, { v: "Near" }, { v: "Mid" }, { v: "Far" }]);
  for (const [i, kind] of ["Scull", "Sweep", "Paddle"].entries()) {
    s.line(i + 2, 1, [{ v: "Ash" }, { v: `P${i + 1}` }, { v: "Scull" }, { v: `N${i + 1}` }]);
    s.line(i + 2, 6, [{ v: kind }, { v: `N${i + 1}` }, { v: `M${i + 1}` }, { v: `F${i + 1}` }]);
  }
  s.validations.push({ sqref: "A2:A4", type: "list", formula1: '"Ash,Fir"' });
  s.validations.push({ sqref: "C2:C4", type: "list", formula1: "$F$2:$F$3" });
  s.validations.push({ sqref: "D2:D4", type: "list", formula1: "G2:H2" });
  return s;
}

/** What the saved file's list at row 2 of `col` reads, once the line of `cells` holds `words` and is saved. */
async function listNow(cells: string, words: string): Promise<string | null | undefined> {
  const file = bookFile("Oars.xlsx", [oars()]);
  await runAo(["open", file], NO_RENDERER);
  const format = join(`${file}.ao`, "format.md");
  const was = readFileSync(format, "utf8");
  const now = was.replace(new RegExp(`^validation ${cells}: .*$`, "mu"), `validation ${cells}: ${words}`);
  expect(now).not.toBe(was);
  writeFileSync(format, now);
  const saved = await runAo(["save", file], NO_RENDERER);
  expect(saved.text).not.toContain("not written");
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const col = cells.charCodeAt(0) - 64;
  return m.model.sheets[0]?.validations.find((v) => v.at.some((a) => a.left === col))?.formula1;
}

it("writes the cells typed after the choices of a list with $", async () => {
  expect(await listNow("A2:A4", "takes one of: Scull, Sweep (from F2:F3)")).toBe("$F$2:$F$3");
  expect(await listNow("C2:C4", "takes one of: Scull, Sweep, Paddle (from F2:F4)")).toBe("$F$2:$F$4");
});

it("keeps a range as it is typed where the list read its own row's cells, or some $ stands in it", async () => {
  expect(await listNow("D2:D4", "takes one of: N1, M1, F1 (from G2:I2)")).toBe("G2:I2");
  expect(await listNow("C2:C4", "takes one of: Scull, Sweep, Paddle (from F$2:F$4)")).toBe("F$2:F$4");
});
