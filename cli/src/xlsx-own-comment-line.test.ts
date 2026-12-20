// A `#` line of the writer's own in a sheet file, which names no fact of the file, is said under "Also:" as kept by no
// save, and `save --close` closes the folder: it was "Not written, to fix", and the folder would not close. A changed
// fact line, which asks for what no line does, stays not written.
import { readFileSync, writeFileSync } from "node:fs";
import { existsSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheet "Pens": pens and their ewes. */
function pens(): XSheet {
  const s = new XSheet("Pens");
  s.line(1, 1, [{ v: "Pen" }, { v: "Ewes" }]);
  s.line(2, 1, [{ v: "Hurdle" }, { v: 12 }]);
  s.line(3, 1, [{ v: "Wattle" }, { v: 9 }]);
  return s;
}

/** The book opened, `lines` put at the end of its sheet file, and saved with --close. */
async function savedWith(lines: string): Promise<{ file: string; exit: number; text: string }> {
  const file = bookFile("Pens.xlsx", [pens()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  const sheet = join(`${file}.ao`, "sheets", "Pens.md");
  writeFileSync(sheet, `${readFileSync(sheet, "utf8").trimEnd()}\n${lines}\n`);
  const r = await runAo(["save", file, "--close"], NO_RENDERER);
  return { file, ...r };
}

describe("a # line in a sheet file", () => {
  it("of the writer's own is said as kept by no save, and the folder closes", async () => {
    const r = await savedWith("# counted on Friday\nA4: Paddock\nB4: 14");
    expect(r.text).not.toContain("Not written");
    expect(r.text).toMatch(/^- sheets\/Pens\.md line \d+, # counted on Friday: kept by no save/mu);
    expect(r.exit).toBe(0);
    expect(existsSync(`${r.file}.ao`)).toBe(false);
  });

  it("that changes a fact of the file is not written, and the folder stays", async () => {
    const r = await savedWith("# frozen at A2\nA4: Paddock");
    expect(r.text).toMatch(/Not written, to fix:\n- sheets\/Pens\.md line \d+: # frozen at A2: a # line/u);
    expect(existsSync(`${r.file}.ao`)).toBe(true);
  });
});
