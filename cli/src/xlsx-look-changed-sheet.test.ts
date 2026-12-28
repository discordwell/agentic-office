// ao look naming no sheet and no pages, on a book that prints past its first twenty pages: the sheets this session's
// saves changed are drawn alone, and the look says how to draw the book from its first page; where the session
// changed none, the book is drawn from its first page. A stand-in soffice draws the pages and keeps the copy it got.
import { chmodSync, readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies } from "./testing/files.ts";
import { drawing } from "./testing/toc.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const REACHES = ["Shoal", "Riffle", "Glide"];

/** Sheet "Soundings": 1,500 depths, each of a reach, which prints some thirty pages. */
function soundings(): XSheet {
  const s = new XSheet("Soundings");
  s.line(1, 1, [{ v: "reach" }, { v: "depth" }]);
  for (let k = 0; k < 1500; k++)
    s.line(k + 2, 1, [{ v: REACHES[k % 3] ?? "" }, { v: 1 + ((k * 7) % 40) / 10 }]);
  return s;
}

/** Sheet "Upshot": a title over the three reaches. */
function upshot(): XSheet {
  const s = new XSheet("Upshot");
  s.line(1, 1, [{ v: "Depth by reach" }]);
  REACHES.forEach((r, k) => s.line(k + 3, 1, [{ v: r }]));
  return s;
}

/** The book opened, its Upshot title changed and saved when `change`, then looked at: what it said, the sheets drawn. */
async function looked(change: boolean): Promise<{ text: string; drawn: string[] }> {
  const file = bookFile("Fathoms.xlsx", [soundings(), upshot()]);
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  if (change) {
    const sheet = join(`${file}.ao`, "sheets/Upshot.md");
    writeFileSync(sheet, readFileSync(sheet, "utf8").replace("A1: Depth by reach", "A1: Mean depth by reach"));
    expect((await runAo(["save", file], NO_RENDERER)).exit).toBe(0);
  }
  const env = drawing([["1"]]);
  const given = join(dirname(env["SOFFICE"] ?? ""), "given.xlsx");
  const keeper = join(dirname(env["SOFFICE"] ?? ""), "keeper");
  writeFileSync(keeper, `#!/bin/sh\nfor a in "$@"; do last="$a"; done\ncp "$last" "${given}"\nexec "${env["SOFFICE"] ?? ""}" "$@"\n`);
  chmodSync(keeper, 0o755);
  const said = await runAo(["look", file], { ...env, SOFFICE: keeper });
  const m = modelOf(new Uint8Array(readFileSync(given)));
  if (typeof m === "string") throw new Error(m);
  return { text: said.text, drawn: m.model.sheets.filter((s) => s.state === "visible").map((s) => s.name) };
}

it("draws the sheet the session's saves changed alone, and says how to draw the book from its first page", async () => {
  const { text, drawn } = await looked(true);
  expect({ drawn, first: text.split("\n")[0] }).toEqual({
    drawn: ["Upshot"],
    first: `1 page of Fathoms.xlsx (sheet "Upshot" alone, which this session's saves changed):`,
  });
  expect(text).toContain("--pages 1-20 draws the book from its first page");
});

it("draws the book from its first page where the session changed no sheet", async () => {
  const { text, drawn } = await looked(false);
  expect(drawn).toEqual(["Soundings", "Upshot"]);
  expect(text).not.toContain("alone");
});
