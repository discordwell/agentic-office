// A line break typed as ↵, the sign Word files' and decks' folders write one as, in a workbook's folder: a cell, a
// note and a formula's text take a line break, without the spaces typed to set the sign apart, and no part of the file
// holds the sign. One the file itself holds reads \↵ in the folder and stays.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core/opc";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { bookFile } from "./testing/books.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const ao = (...args: string[]) => runAo(args, NO_RENDERER);
const sheetFile = (file: string, sheet = "Sheet1"): string => join(`${file}.ao`, "sheets", `${sheet}.md`);

/** A new workbook whose sheet's file is `lines`, saved. */
async function saved(...lines: string[]): Promise<string> {
  const file = written("Winkles.xlsx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(sheetFile(file), `${lines.join("\n")}\n`);
  const s = await ao("save", file);
  expect(s.exit, s.text).toBe(0);
  return file;
}

/** The words each cell of the first sheet shows, and its notes'. */
function held(file: string): string[] {
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (typeof m === "string") throw new Error(m);
  const s = m.model.sheets[0];
  const cells = (s?.cells.rowNumbers() ?? []).flatMap((r) => s?.cells.row(r) ?? []);
  const words = cells.flatMap(({ cached: v }) => (v?.kind === "text" ? [v.s] : v?.kind === "number" ? [String(v.n)] : []));
  return [...words, ...(s?.notes ?? []).map((n) => n.text)];
}

/** Whether a part of the file holds the sign. */
function signed(file: string): boolean {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  if (!o.ok) throw new Error(o.refusal.detail);
  return packageParts(o.doc).some(({ name }) => {
    const x = partXml(o.doc, name);
    return x?.ok === true && x.xml.text.includes("↵");
  });
}

describe("↵ typed in a sheet's file", () => {
  it("is a line break in a row line, a cell line, a formula's text and a note", async () => {
    const file = await saved(
      "1 | Neap tide ↵ at nine | Skiffs |",
      "2 | Dabs↵Sprat | 4 |",
      'A4: ="Gaffs ↵ " & B2',
      "A5: Winkles ↵   by the pail",
      "  note on A5: Ask twice ↵ then leave",
    );
    expect(held(file)).toEqual([
      "Neap tide\nat nine",
      "Skiffs",
      "Dabs\nSprat",
      "4",
      "Gaffs\n4",
      "Winkles\n   by the pail",
      "Ask twice\nthen leave",
    ]);
    expect(signed(file)).toBe(false);
    expect(readFileSync(sheetFile(file), "utf8")).toMatch(/^A1: Neap tide\\nat nine$/mu);
  });

  it("stays the sign where the file itself holds it, and is written as one after \\", async () => {
    const s = new XSheet("Levers");
    s.line(1, 1, [{ v: "Press ↵ to land" }, { v: 3 }]);
    const file = bookFile("Levers.xlsx", [s]);
    await ao("open", file);
    const path = sheetFile(file, "Levers");
    expect(readFileSync(path, "utf8")).toMatch(/^A1: Press \\↵ to land$/mu);
    writeFileSync(path, `${readFileSync(path, "utf8").replace(/^B1: 3$/mu, "B1: 4")}A2: Or \\↵ twice\n`);
    expect((await ao("save", file)).exit).toBe(0);
    expect(held(file)).toEqual(["Press ↵ to land", "4", "Or ↵ twice"]);
  });
});

describe("↵ typed in a chart's title", () => {
  it("is a space, as a break in a title reads in charts.md", async () => {
    const file = await saved("1 | Skiffs | Dabs |", "2 | Limpet | 4 |", "3 | Sprat | 6 |");
    const path = join(`${file}.ao`, "charts.md");
    const line = 'chart: column "Dabs ↵ by skiff" · at E1:K15 · categories A2:A3 · series B2:B3 named B1';
    writeFileSync(path, readFileSync(path, "utf8").replace("(no charts)", `## Sheet1\n${line}`));
    expect((await ao("save", file)).exit).toBe(0);
    expect(readFileSync(path, "utf8")).toMatch(/^chart 1: column "Dabs by skiff" /mu);
    expect(signed(file)).toBe(false);
  });
});
