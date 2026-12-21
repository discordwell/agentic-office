// A save that does not write a line but writes a formula reading that line's cell: the receipt names the formula under
// the line, with what it shows now, so the error or old value it reads is tied to the line to fix.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Skep": a header and four lots, each with its frames and its cost. */
function skep(): XSheet {
  const s = new XSheet("Skep");
  s.line(1, 1, [{ v: "lot" }, { v: "frames" }, { v: "cost" }]);
  const lots: [string, number, number][] = [
    ["umbel", 4, 20],
    ["vetch", 5, 35],
    ["woad", 2, 18],
    ["comfrey", 3, 21],
  ];
  lots.forEach(([lot, n, cost], k) => s.line(2 + k, 1, [{ v: lot }, { v: n }, { v: cost }]));
  return s;
}

/** The book opened, its sheet file changed by `edit`, and saved: the receipt. */
async function receiptOf(edit: (laid: string) => string): Promise<string> {
  const file = bookFile("Skep.xlsx", [skep()]);
  await runAo(["open", file], NO_RENDERER);
  const sheet = join(`${file}.ao`, "sheets", "Skep.md");
  const laid = readFileSync(sheet, "utf8");
  expect(laid).toContain("4 | woad | 2 | 18\n");
  writeFileSync(sheet, edit(laid));
  return (await runAo(["save", file], NO_RENDERER)).text;
}

/** The line number `text` starts at in `file`. */
const lineOf = (file: string, text: string): number => file.slice(0, file.indexOf(text)).split("\n").length;

describe("a formula the save wrote over a cell whose line it did not write", () => {
  it("is named under that line with the error it shows", async () => {
    let text = "";
    const receipt = await receiptOf((laid) => {
      text = `${laid}A7: frames in all\nB7: =SUMM(B2:B5)\nA8: cost a frame\nB8: =SUM(C2:C5)/B7\n`;
      return text;
    });
    const line = lineOf(text, "B7: =SUMM");
    expect(receipt).toMatch(/Not written, to fix:\n- sheets\/Skep\.md line \d+: B7 \(empty\) → =SUMM\(B2:B5\): not written/u);
    expect(receipt).toContain(
      `- B8 =SUM(C2:C5)/B7 (#DIV/0! now), written by this save, reads B7 as it was before the save, since sheets/Skep.md line ${line} was not written`,
    );
  });

  it("is named with the value it reads from before the save", async () => {
    let text = "";
    const receipt = await receiptOf((laid) => {
      text = `${laid.replace("4 | woad | 2 | 18", "4 | woad | some | 18")}E1: cost a frame\nE4: =C4/B4\n`;
      return text;
    });
    const line = lineOf(text, "4 | woad | some");
    expect(receipt).toContain(`line ${line}: B4 2 → some: not written`);
    expect(receipt).toContain(
      `- E4 =C4/B4 (9 now), written by this save, reads B4 as it was before the save, since sheets/Skep.md line ${line} was not written`,
    );
  });

  it("names no formula when every line is written", async () => {
    const receipt = await receiptOf((laid) => `${laid}A7: frames in all\nB7: =SUM(B2:B5)\nB8: =SUM(C2:C5)/B7\n`);
    expect(receipt).not.toContain("Not written");
    expect(receipt).not.toContain("as it was before the save");
  });
});
