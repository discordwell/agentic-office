// Signs of Markdown and HTML typed in a workbook's cells: `**Total**` is the word in bold, `&amp;` an & and `<br>` a new
// line in the cell, where each stood in the cell as typed. After a leading ' they are text.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { readWorkbook } from "@agentic-office/service/core/sml";
import { parseA1 } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The cell at `a1` of the file's first sheet: what it holds and whether it is bold. */
function cellOf(file: string, a1: string) {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const read = opened.ok ? readWorkbook(opened.doc) : null;
  const p = parseA1(a1);
  if (read?.ok !== true || !p.ok) throw new Error("no workbook");
  const cell = read.model.sheets[0]?.cells.get(p.range.top, p.range.left);
  return { input: cell?.input, bold: cell !== undefined && read.model.styles.classOf(cell.xf)?.font.bold === true };
}

async function shore(...lines: readonly string[]) {
  const file = join(dirname(written("Shore.txt", new Uint8Array())), "Shore.xlsx");
  await runAo(["new", file], {});
  const at = join(`${file}.ao`, "sheets", "Sheet1.md");
  writeFileSync(at, `${readFileSync(at, "utf8")}\n${lines.join("\n")}\n`);
  return { file, at, ...(await runAo(["save", file], {})) };
}

it("** round a cell's words makes it bold", async () => {
  const { file, exit, text } = await shore("| **Weed** | **Creels** |", "| Kelp | 4 |", "| **Total** | **9** |");
  expect(exit, text).toBe(0);
  expect(cellOf(file, "A1")).toEqual({ input: { kind: "text", s: "Weed" }, bold: true });
  expect(cellOf(file, "A3")).toEqual({ input: { kind: "text", s: "Total" }, bold: true });
  expect(cellOf(file, "B3")).toEqual({ input: { kind: "number", n: 9 }, bold: true });
  expect(cellOf(file, "A2").bold).toBe(false);
  expect(text).toContain("`**words**` read as the words, the cell bold");
});

it("** round some of its words goes, and in a row put in", async () => {
  const rows = ["| Weed | Creels | Days |", "| Kelp **only** | 4 | 2 |", ...["Laver", "Tangle", "Wrack", "Eelgrass"].map((w, k) => `| ${w} | ${k + 5} | 3 |`)];
  const { file, at, exit, text } = await shore(...rows);
  expect(exit, text).toBe(0);
  expect(cellOf(file, "A2")).toEqual({ input: { kind: "text", s: "Kelp only" }, bold: false });
  expect(readFileSync(at, "utf8")).toMatch(/^2 \| Kelp only/mu);
  writeFileSync(at, readFileSync(at, "utf8").replace(/^(2 \|.*)$/mu, "$1\n+ | **Dulse** | 3 | 1"));
  const again = await runAo(["save", file], {});
  expect(again.exit, again.text).toBe(0);
  expect(cellOf(file, "A3").input).toEqual({ kind: "text", s: "Dulse" });
});

it("HTML's signs are what they show", async () => {
  const { file, exit, text } = await shore("A1: Salt &amp; sun", "A2: Kelp<br>and dulse", "A3: 5", "A4: =IF(A3&lt;6,\"low\",\"high\")");
  expect(exit, text).toBe(0);
  expect(cellOf(file, "A1").input).toEqual({ kind: "text", s: "Salt & sun" });
  expect(cellOf(file, "A2").input).toEqual({ kind: "text", s: "Kelp\nand dulse" });
  expect(cellOf(file, "A4").input).toMatchObject({ kind: "formula", text: '=IF(A3<6,"low","high")' });
  expect(text).toContain("`&amp;` is read as &");
});

it("HTML's tags for bold are the bold of the cell, and those of a part go", async () => {
  const { file, exit, text } = await shore("A1: <b>Weed</b>", "A2: <strong>Total</strong>", "A3: Kelp <i>only</i>");
  expect(exit, text).toBe(0);
  expect(cellOf(file, "A1")).toEqual({ input: { kind: "text", s: "Weed" }, bold: true });
  expect(cellOf(file, "A2")).toEqual({ input: { kind: "text", s: "Total" }, bold: true });
  expect(cellOf(file, "A3")).toEqual({ input: { kind: "text", s: "Kelp only" }, bold: false });
  expect(text).toContain("`<i>` as its words with no look");
});

it("signs after a leading ' are text, and stay so in a line edited", async () => {
  const { file, at, exit, text } = await shore("A1: '**Weed** &amp; <br>");
  expect(exit, text).toBe(0);
  expect(cellOf(file, "A1")).toEqual({ input: { kind: "text", s: "**Weed** &amp; <br>" }, bold: false });
  writeFileSync(at, readFileSync(at, "utf8").replace("<br>", "<br> here"));
  expect((await runAo(["save", file], {})).exit).toBe(0);
  expect(cellOf(file, "A1").input).toEqual({ kind: "text", s: "**Weed** &amp; <br> here" });
});
