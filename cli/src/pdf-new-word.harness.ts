// ao new on a PDF from a Word file, drawn by the real soffice (SOFFICE or the one on the PATH): as it prints, its
// tracked changes accepted and its comment not drawn, the receipt counting both; with its changes marked when asked;
// and a Word file's pages brought into a PDF by a page-order.md line.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, beforeAll, expect, it } from "vitest";
import { sofficeOf } from "@agentic-office/host/soffice";
import { runAo } from "./cli.ts";
import { removeCopies } from "./testing/files.ts";
import { besides, folderLines, pageMd, removeFolders, textPdf } from "./testing/page-files.ts";
import { surveyReport } from "./testing/print-sources.ts";

let env: NodeJS.ProcessEnv = {};
beforeAll(() => {
  const real = sofficeOf(process.env);
  if (real === null) throw new Error("the harness needs LibreOffice: set SOFFICE to its soffice");
  env = { PATH: process.env["PATH"] ?? "", SOFFICE: real };
});
afterEach(removeCopies);
afterEach(removeFolders);

it("draws a Word file as it prints, its changes accepted and its comment not drawn", async () => {
  const file = besides({ "survey.docx": surveyReport() })["survey.docx"] ?? "";
  const before = readFileSync(file);
  const made = join(dirname(file), "survey.pdf");
  const said = await runAo(["new", made, "--from", file], env);
  expect(said.exit).toBe(0);
  const lines = said.text.split("\n");
  expect(lines[0]).toBe(
    'survey.pdf: 1 page: "survey.docx" as it prints, its 2 tracked changes (1 insertion and 1 deletion) shown as accepted and its 1 comment not drawn. survey.docx is as it was.',
  );
  expect(lines[1]).toContain("`· with changes` after its name draws them marked");
  expect(said.text).toMatch(/Drawn by LibreOffice \d+\.\d+, not Word/u);
  expect(pageMd(made, 1)).toContain("checked at dusk by two divers");
  expect(pageMd(made, 1)).not.toContain("first light");
  expect(pageMd(made, 1)).not.toContain("Say which floats");
  expect(readFileSync(file).equals(before)).toBe(true);
});

it("draws the changes marked when asked with changes", async () => {
  const file = besides({ "survey.docx": surveyReport() })["survey.docx"] ?? "";
  const made = join(dirname(file), "marked.pdf");
  const said = await runAo(["new", made, "--from", `${file} · with changes`], env);
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toContain(
    '"survey.docx" with its 2 tracked changes (1 insertion and 1 deletion) marked and its 1 comment not drawn',
  );
  expect(pageMd(made, 1)).toContain("first light");
  expect(pageMd(made, 1)).toContain("dusk");
});

it("brings a Word file's pages into a PDF where a page-order.md line stands", async () => {
  const minutes = textPdf([{ lines: ["Minutes of the spring meeting"] }, { lines: ["Actions agreed"] }]);
  const file = besides({ "minutes.pdf": minutes, "survey.docx": surveyReport() })["minutes.pdf"] ?? "";
  await runAo(["open", file], env);
  const at = join(`${file}.ao`, "page-order.md");
  const [one = "", two = ""] = folderLines(file, "page-order.md").filter((l) => l.startsWith("{"));
  rmSync(at, { force: true });
  writeFileSync(at, `${one}\nall of "survey.docx"\n${two}\n`);
  const said = await runAo(["save", file], env);
  expect(said.exit).toBe(0);
  expect(said.text.split("\n")[0]).toBe("minutes.pdf: 3 pages.");
  expect(said.text).toContain("Accepted as Word prints the final document");
  expect(pageMd(file, 2)).toContain("checked at dusk by two divers");
  expect(pageMd(file, 3)).toContain("Actions agreed");
});
