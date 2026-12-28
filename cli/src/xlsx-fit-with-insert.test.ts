// A width line that fits whole columns is written in a save that also inserts rows, as it is in a save of its own:
// the receipt lists it, the saved file holds the fitted widths, and format.md is laid out with them.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** The width of a column of the saved file's first sheet. */
function widthOf(file: string, col: number): number | undefined {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  return s?.cols.get(col)?.size ?? s?.defaultWidth;
}

/** Sheet "Guilds": in A a guild's long name, in B its rank, both columns 20 wide. */
function guilds(): XSheet {
  const s = new XSheet("Guilds");
  s.cols.push({ min: 1, max: 2, width: 20 });
  s.line(1, 1, [{ v: "Guild" }, { v: "Rank" }]);
  for (let r = 2; r <= 5; r++)
    s.line(r, 1, [{ v: `the jetty and chandlery restoration guild, number ${String(r)}` }, { v: "tally" }]);
  return s;
}

describe("a width line that fits whole columns, in a save that inserts a row", () => {
  it("is written and listed, and format.md shows the fitted widths", async () => {
    const file = bookFile("Guilds.xlsx", [guilds()]);
    await runAo(["open", file], NO_RENDERER);
    const format = join(`${file}.ao`, "format.md");
    const sheet = join(`${file}.ao`, "sheets/Guilds.md");
    const was = readFileSync(format, "utf8");
    expect(was).toMatch(/^widths: A:B 20$/mu);
    writeFileSync(format, was.replace(/^widths: A:B 20$/mu, "widths: A:B fit"));
    writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n+ | the towpath guild | tally\n`);
    const saved = await runAo(["save", file], NO_RENDERER);
    const laid = readFileSync(format, "utf8");
    expect({
      exit: saved.exit,
      listed: /^- format\.md line \d+: A:B fit$/mu.test(saved.text),
      wider: (widthOf(file, 1) ?? 0) > 20,
      narrower: (widthOf(file, 2) ?? 99) < 20,
      laid: /^widths: A:B 20$/mu.test(laid),
    }).toEqual({ exit: 0, listed: true, wider: true, narrower: true, laid: false });
  });
});
