// ao new <file.docx> --from <file.pdf>: a small figure set under or over the words' baseline stays between the letters it
// stands between, as a subscript or superscript, however far it is set from the baseline, and is no page number where
// it is the last thing on the page. The pages are drawn by hand: at 11 pt "Water is H" is 51.3 pt wide in Helvetica and
// "The tank holds 5 m" 91.7, and a figure of 9 pt 5.
import { readFileSync } from "node:fs";
import { afterAll, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { drawnPdf, words } from "./testing/drawn-pdf.ts";
import { removeCopies, written } from "./testing/files.ts";

afterAll(removeCopies);

/** The words of the file one page drawn is made into, a line a paragraph, and the receipt. */
async function made(page: readonly string[]): Promise<{ body: string[]; said: string }> {
  const pdf = written("tank.pdf", drawnPdf([page]));
  const docx = pdf.replace(/\.pdf$/u, ".docx");
  const out = await runAo(["new", docx, "--from", pdf], { PATH: "" });
  expect(out.exit, out.text).toBe(0);
  const body = readFileSync(`${docx}.ao/body.md`, "utf8").split("\n").map((l) => l.replace(/^\{\w+\} /u, ""));
  return { body, said: out.text };
}

it("a subscript in a page's last line is no page number", async () => {
  const { body, said } = await made([
    words(72, 80, "What the tank is filled with, and by whom.", "F 11"),
    words(72, 740, "Water is H", "F 11"),
    words(123.3, 745.5, "2", "F 9"),
    words(128.3, 740, "O and the yard is dry.", "F 11"),
  ]);
  expect(body).toContain("Water is H<sub>2</sub>O and the yard is dry.");
  expect(said).not.toContain("page number");
}, 120_000);

it("a superscript stays in its line", async () => {
  const { body } = await made([
    words(72, 80, "What the tank is filled with, and by whom.", "F 11"),
    words(72, 200, "The tank holds 5 m", "F 11"),
    words(163.7, 194.5, "3", "F 9"),
    words(168.7, 200, " a day and is full by noon.", "F 11"),
  ]);
  expect(body).toContain("The tank holds 5 m<sup>3</sup> a day and is full by noon.");
}, 120_000);
