// A save of page-order.md whose lines bring in a deck's pages drawn with print settings, by the real soffice (SOFFICE
// or the one on the PATH): a handout put between the file's own pages, and some of a deck's notes pages turned, each
// page where its line stands, with the words of its slides, and from-lines that say which slides it holds.
import { rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf } from "./testing/page-files.ts";
import { gaugeDeck } from "./testing/print-sources.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeFolders);

const minutes = textPdf([{ lines: ["Minutes of the spring meeting"] }, { lines: ["Actions agreed"] }]);
const pageLines = (file: string): string[] =>
  folderLines(file, "page-order.md").filter((l) => l.startsWith("{"));
function writeOrder(file: string, lines: readonly string[]): void {
  const at = join(`${file}.ao`, "page-order.md");
  rmSync(at, { force: true });
  writeFileSync(at, `${lines.join("\n")}\n`);
}

it("brings a handout of a deck in between the file's own pages, drawn as the line asks", async () => {
  const file = besides({ "minutes.pdf": minutes, "gauges.pptx": gaugeDeck() })["minutes.pdf"] ?? "";
  await runAo(["open", file], env);
  const [one = "", two = ""] = pageLines(file);
  writeOrder(file, [one, 'all of "gauges.pptx" · 2 slides a page · A4', two]);
  const said = await runAo(["save", file], env);
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toBe("minutes.pdf: 5 pages.");
  expect(said.text).toContain('pages 2-4 are pages 1-3 of "gauges.pptx" drawn · 2 slides a page · A4');
  expect(said.text).toContain('Left out: the hidden slide 4 of "gauges.pptx"');
  const lines = pageLines(file);
  expect(lines[1]).toContain('A4 portrait · from "gauges.pptx" slides 1-2');
  expect(lines[2]).toContain('from "gauges.pptx" slides 3 and 5');
  expect(pageMd(file, 2)).toContain("Where the gauges stand");
  expect(pageMd(file, 3)).toContain("Repairs by quarter");
  expect(pageMd(file, 5)).toContain("Actions agreed");
});

it("brings in some of a deck's notes pages, turned as the line asks", async () => {
  const file = besides({ "minutes.pdf": minutes, "gauges.pptx": gaugeDeck() })["minutes.pdf"] ?? "";
  await runAo(["open", file], env);
  const [one = "", two = ""] = pageLines(file);
  writeOrder(file, [one, two, 'pages 2-3 of "gauges.pptx" · slides with notes · turn right']);
  const said = await runAo(["save", file], env);
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toBe("minutes.pdf: 4 pages.");
  expect(said.text).toContain("page 3 (page 2 of \"gauges.pptx\") a quarter turn right");
  expect(pageLines(file)[2]).toContain('from "gauges.pptx" slide 2 with notes');
  expect(pageMd(file, 3)).toContain("Notes for slide 2");
  expect(pageMd(file, 4)).toContain("Notes for slide 3");
});
