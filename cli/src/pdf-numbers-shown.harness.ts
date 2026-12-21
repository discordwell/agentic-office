// Numbers in a face that is not installed here, in columns as wide as Excel fits them to that face, drawn by the real
// soffice (SOFFICE or the one on the PATH): every number stands on the page, none as ###.
import { dirname, join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { besides, pageMd, removeFolders } from "./testing/page-files.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeFolders);

/** Each number, and its column's width as Excel fits it to Tahoma 11: 0.546 em a digit, 0.303 a comma, 5 pixels over. */
const NUMBERS: [number, string, number][] = [
  [98765, "98,765", 7.43],
  [1234567, "1,234,567", 10],
  [45678901, "45,678,901", 11.14],
  [250000000, "250,000,000", 12.29],
];

it("shows every number whose column fits it in the file's own face", async () => {
  const s = new XSheet("Dowels");
  s.line(1, 1, NUMBERS.map((_, i) => ({ v: `week ${i + 1}`, s: { font: { name: "Tahoma" } } })));
  s.line(2, 1, NUMBERS.map(([v]) => ({ v, s: { font: { name: "Tahoma" }, numFmt: "#,##0" } })));
  NUMBERS.forEach(([, , width], i) => s.cols.push({ min: i + 1, max: i + 1, width }));
  const path = besides({ "dowels.xlsx": writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false }) })["dowels.xlsx"] ?? "";
  const made = join(dirname(path), "dowels.pdf");
  const said = await runAo(["new", made, "--from", path], env);
  expect(said.exit).toBe(0);
  const page = pageMd(made, 1);
  for (const [, shown] of NUMBERS) expect(page).toContain(shown);
  expect(page).not.toContain("###");
}, 60_000);
