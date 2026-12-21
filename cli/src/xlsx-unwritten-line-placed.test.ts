// A line of format.md a save does not write, when the save lays format.md out anew, stays in it as written, under its
// sheet, so that the next save reads it again; the receipt quotes it whole with its sheet and its number there.
// A line of a file the folder keeps as written is named as before.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const at = (file: string, path: string): string => join(`${file}.ao`, path);
const read = (file: string, path: string): string => readFileSync(at(file, path), "utf8");

/** Corbel.xlsx: sheets Corbel and Soffit, each two words with a count beside each. */
function book(): string {
  const sheets = ["Corbel", "Soffit"].map((name) => {
    const s = new XSheet(name);
    s.line(1, 1, [{ v: "north" }, { v: 5 }]);
    s.line(2, 1, [{ v: "south" }, { v: 6 }]);
    return s;
  });
  return bookFile("Corbel.xlsx", sheets);
}

/** format.md with `lines` added under each sheet's `## ` line, by sheet. */
function withLooks(text: string, looks: Readonly<Record<string, readonly string[]>>): string {
  return text
    .replace(/\n$/u, "")
    .split("\n")
    .flatMap((l) => [l, ...(looks[l.replace(/^## /u, "")] ?? [])])
    .join("\n")
    .concat("\n");
}

describe("a format.md line not written by a save that lays format.md out anew", () => {
  it("stays under its sheet, and is quoted whole with its number there", async () => {
    const file = book();
    await runAo(["open", file], NO_RENDERER);
    const looks = withLooks(read(file, "format.md"), {
      Corbel: ["A1: bold", "A2: italic", "A1:B2: fill FFF2CC"],
      Soffit: ["A1: bold", "B1: like Quoin!B5"],
    });
    writeFileSync(at(file, "format.md"), looks);
    const cells = `${read(file, "sheets/Corbel.md")}C1: =SUMM(B1)\n`;
    writeFileSync(at(file, "sheets/Corbel.md"), cells);
    const saved = await runAo(["save", file], NO_RENDERER);
    const now = read(file, "format.md");
    expect(now).not.toBe(looks);
    expect(now).toMatch(/^## Soffit\n(?:(?!##).*\n)*B1: like Quoin!B5$/mu);
    const n = now.split("\n").indexOf("B1: like Quoin!B5") + 1;
    expect(saved.text).toContain(
      `- format.md line ${n}, under ## Soffit: B1: like Quoin!B5: not written, since no sheet Quoin`,
    );
    const m = cells.split("\n").indexOf("C1: =SUMM(B1)") + 1;
    expect(read(file, "sheets/Corbel.md")).toContain("C1: =SUMM(B1)");
    expect(saved.text).toContain(`- sheets/Corbel.md line ${m}: C1 (empty) → =SUMM(B1): not written`);
  });
});
