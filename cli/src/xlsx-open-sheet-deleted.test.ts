// The sheet a workbook opens on deleted beside a new one that takes its words, its lines of format.md and charts.md
// taken out with it: nothing is said to be not written, the file opens on its first sheet, where it opened on the
// last, and the words the new sheet shows are no leftovers of the deleted one.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { writeXlsx, XSheet } from "@agentic-office/bench/generator/xlsx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { modelOf } from "@agentic-office/service/folder/xlsx";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };

/** Sheets "Jobs", which the file opens on, with a large title and a boxed heading, "Rates" and "Crew". */
async function opened(): Promise<{ readonly file: string; readonly at: (path: string) => string }> {
  const jobs = new XSheet("Jobs");
  jobs.line(1, 1, [{ v: "Jobs of the slipway", s: { font: { bold: true, size: 14 } } }]);
  jobs.line(3, 1, ["Job", "Hours"].map((v) => ({ v, s: { font: { bold: true }, border: "thin" } })));
  ["Winch greased", "Cradle welded"].forEach((v, k) => jobs.line(k + 4, 1, [{ v }, { v: 3 + k }]));
  const rates = new XSheet("Rates");
  rates.line(1, 1, [{ v: "Rate" }, { v: 22 }]);
  const crew = new XSheet("Crew");
  crew.line(1, 1, [{ v: "Name" }]);
  const file = written("Slipway.xlsx", writeXlsx({ title: "Slipway", sheets: [jobs, rates, crew], names: [], date1904: false }));
  expect((await runAo(["open", file], NO_RENDERER)).exit).toBe(0);
  return { file, at: (path) => join(`${file}.ao`, path) };
}

const rewrite = (path: string, change: (text: string) => string): void =>
  writeFileSync(path, change(readFileSync(path, "utf8")));

/** The saved file's sheets in tab order, the one it opens on marked with *, by the workbook's own part. */
function tabs(file: string): string[] {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["spreadsheet"]);
  const m = modelOf(new Uint8Array(readFileSync(file)));
  if (!o.ok || typeof m === "string") throw new Error("the saved file does not open");
  const xml = (part: string): string => {
    const x = partXml(o.doc, part as PartName);
    return x?.ok === true ? x.xml.text : "";
  };
  const open = Number(/activeTab="(\d+)"/u.exec(xml("/xl/workbook.xml"))?.[1] ?? 0);
  return m.model.sheets.map((s, k) => {
    const selected = s.part !== null && xml(s.part).includes('tabSelected="1"');
    return `${s.name}${k === open ? "*" : ""}${selected ? " selected" : ""}`;
  });
}

/** Jobs deleted, a sheet Work added first with its rows, and its section of format.md taken out. */
function replaced(at: (path: string) => string): void {
  rewrite(at("book.md"), (t) => t.replace(/^1\. Jobs.*$/mu, "Work"));
  writeFileSync(at("sheets/Work.md"), "A1: Job\nB1: Hours\nA2: Winch greased\nB2: 3\nA3: Cradle welded\nB3: 4\n");
  rewrite(at("format.md"), (t) => t.replace(/^## Jobs\n[\s\S]*?(?=^## )/mu, ""));
}

describe("the sheet a workbook opens on, deleted beside a new one", () => {
  it("is all written, and the file opens on its first sheet", async () => {
    const { file, at } = await opened();
    replaced(at);
    const { text, exit } = await runAo(["save", file], NO_RENDERER);
    expect(text).not.toContain("Not written");
    expect(exit).toBe(0);
    expect(tabs(file)).toEqual(["Work* selected", "Rates", "Crew"]);
  });

  it("leaves no words the new sheet shows to be removed, and names them", async () => {
    const { file, at } = await opened();
    replaced(at);
    const { text } = await runAo(["save", file], NO_RENDERER);
    const line = text.split("\n").find((l) => l.includes("the deleted sheet Jobs")) ?? "";
    expect(line).not.toContain("to remove");
    expect(line).toMatch(/none, in any part\. Not counted, .*"Hours", "Winch greased", "Cradle welded"/u);
  });

  it("is deleted with its file, its lines left in format.md", async () => {
    const { file, at } = await opened();
    rewrite(at("book.md"), (t) => t.replace(/^1\. Jobs.*\n/mu, ""));
    rmSync(at("sheets/Jobs.md"));
    const { text, exit } = await runAo(["save", file], NO_RENDERER);
    expect(text).not.toContain("Not written");
    expect(exit).toBe(0);
    expect(tabs(file)).toEqual(["Rates* selected", "Crew"]);
  });
});
