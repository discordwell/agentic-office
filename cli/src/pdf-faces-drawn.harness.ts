// The faces a drawing by the real soffice (SOFFICE or the one on the PATH) puts in place of a workbook's: each named
// with its own, and none that only the workbook's theme or default style names.
import { dirname, join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { besides, removeFolders } from "./testing/page-files.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeFolders);

it("names what drew each face the cells are set in", async () => {
  const s = new XSheet("Dowels");
  const set = (name: string) => ({ font: { name } });
  s.line(1, 1, [{ v: "cotters", s: set("Constantia") }, { v: "kept by the saw", s: set("Verdana") }]);
  s.line(2, 1, [{ v: "spindles", s: set("Constantia") }, { v: "kept by the drill", s: set("Verdana") }]);
  s.cols.push({ min: 1, max: 2, width: 24 });
  const path = besides({ "dowels.xlsx": writeXlsx({ title: "Dowels", sheets: [s], names: [], date1904: false }) })["dowels.xlsx"] ?? "";
  const said = await runAo(["new", join(dirname(path), "dowels.pdf"), "--from", path], env);
  expect(said.exit).toBe(0);
  const line = said.text.split("\n").find((l) => l.startsWith("Drawn by LibreOffice")) ?? "";
  const named = [...line.matchAll(/"([^"]+)" is not installed here, drawn with ([^,]+),/gu)].map((m) => [m[1], m[2]]);
  expect(named.map(([face]) => face)).toEqual(["Constantia", "Verdana"]);
  expect(named.filter(([, by]) => (by ?? "").includes(" or "))).toEqual([]);
  expect(line).not.toContain("Calibri");
}, 240_000);
