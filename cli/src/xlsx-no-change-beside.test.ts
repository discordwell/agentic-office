// A line that asks for what the workbook holds already is no change, and the lines written in the same call as it, the
// notes beside a sheet's settings and the charts beside a chart's line, are written and named, where the receipt
// answered for all of them that nothing was to change.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

function mill(): XSheet {
  const s = new XSheet("Mill");
  s.line(1, 1, [{ v: "stone" }, { v: "bushels" }]);
  ["bed", "runner", "spare"].forEach((stone, k) => s.line(2 + k, 1, [{ v: stone }, { v: 40 + k }]));
  s.chart = {
    title: "Ground",
    from: [3, 1],
    to: [9, 14],
    series: [{ name: "Mill!$B$1", cat: "Mill!$A$2:$A$4", val: "Mill!$B$2:$B$4" }],
    cache: [{ cat: ["bed", "runner", "spare"], val: [40, 41, 42] }],
  };
  return s;
}

/** The book opened, each file named changed by its edit, and saved: the exit, the receipt and the folder after it. */
async function saved(edits: Readonly<Record<string, (laid: string) => string>>) {
  const file = bookFile("Mill.xlsx", [mill()]);
  await runAo(["open", file], NO_RENDERER);
  const text = (path: string): string => readFileSync(join(`${file}.ao`, path), "utf8");
  for (const [path, edit] of Object.entries(edits)) {
    const laid = text(path);
    const now = edit(laid);
    expect(now).not.toBe(laid);
    writeFileSync(join(`${file}.ao`, path), now);
  }
  const r = await runAo(["save", file], NO_RENDERER);
  return { exit: r.exit, receipt: r.text, text };
}

it("writes a note beside a freeze line that keeps nothing in view", async () => {
  const r = await saved({
    "book.md": (t) => t.replace(/^1\. Mill/mu, "1. Mill · frozen at A1"),
    "sheets/Mill.md": (t) => `${t.trimEnd()}\n  note on A3: dressed in May\n`,
  });
  expect(r.text("sheets/Mill.md")).toMatch(/note on A3[^\n]*: dressed in May/u);
  expect(r.receipt).toContain("note on A3 added");
});
