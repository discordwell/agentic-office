// A line's words changed together with its bold or italic marks: words reworded inside a mark stay one run, as if typed
// over in PowerPoint; a line reworded and marked in one save takes both, whichever of its words stay; and a mark typed
// on words their style makes bold already is written as the words alone, the receipt saying the mark changes nothing.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title and Content"',
  "title: Tides at the old quay",
  "content:",
  "  **Low water falls at noon**",
  "  Two *slow* barges wait",
  "  The harbour opens at nine",
  "",
].join("\n");
const TABLE = [
  '# slide · layout "Title and Content"',
  "title: Berths by month",
  "content:",
  "  | Month | Berths |",
  "  | May | 12 |",
  "",
].join("\n");

async function quay(name: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), SLIDE);
  writeFileSync(join(`${file}.ao`, "slides/01b.md"), TABLE);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slides were not added");
  return file;
}

/** Slide n's words in the file, run by run, each with the bold and italic the run states. */
function runs(file: string, n: number): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const read = partXml(opened.doc, `/ppt/slides/slide${n}.xml`);
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:r>(.*?)<a:t>(.*?)<\/a:t><\/a:r>/gsu)].map(([, props = "", words = ""]) => {
    const of = (name: string): string => new RegExp(` ${name}="(\\d)"`, "u").exec(props)?.[1] ?? "";
    return `${words}|${of("b") === "1" ? "b" : ""}${of("i") === "1" ? "i" : ""}`;
  });
}

/** A save of slide n's line `from` rewritten as `to`: its answer, and the line's runs in the file after it. */
async function reworded(file: string, from: string, to: string, n = 2) {
  edit(file, n, new RegExp(from.replace(/[*|]/gu, String.raw`\$&`), "u"), (l) => l.replace(from, to));
  const saved = await ao("save", file);
  return { ...saved, runs: runs(file, n) };
}

it("keeps words reworded inside a bold or italic mark in one run", async () => {
  const file = await quay("Quay one run.pptx");
  const over = await reworded(file, "Low water falls at noon", "Low water comes at three");
  expect(over.runs).toContain("Low water comes at three|b");
  const more = await reworded(file, "Low water comes at three", "Low water comes at three today");
  expect(more.runs).toContain("Low water comes at three today|b");
  const plain = await reworded(file, "The harbour opens at nine", "The harbour opens at nine sharp");
  expect(plain.runs).toContain("The harbour opens at nine sharp|");
  const beside = await reworded(file, "Two *slow* barges wait", "Two *slower* barges leave");
  expect(beside.runs.filter((r) => /Two|slow|barges/u.test(r))).toEqual(["Two |", "slower|i", " barges leave|"]);
});

it("writes the words of a line whose style is bold already, and says its bold mark changes nothing", async () => {
  const file = await quay("Quay bold already.pptx");
  const idle = (words: string): RegExp =>
    new RegExp(`: bold set on "${words}": already so, since every word of the line is bold`, "gu");
  const part = await reworded(file, "Tides at the old quay", "Tides at the **stone** quay");
  expect([part.exit, part.text.match(idle("stone"))?.length]).toEqual([0, 1]);
  expect(part.text).not.toContain("Not written");
  expect(part.runs[0]).toMatch(/^Tides at the stone quay\|/u);
  const whole = await reworded(file, "Tides at the stone quay", "**High tides at the quay**");
  expect([whole.exit, whole.text.match(idle("High tides at the quay"))?.length]).toEqual([0, 1]);
  const cell = await reworded(file, "Berths |", "**Free berths** |", 3);
  expect([cell.exit, cell.text.match(idle("Free berths"))?.length]).toEqual([0, 1]);
  // The folder's lines are the file's, so the next save has nothing to write.
  expect(readFileSync(slidePath(file, 2), "utf8")).toContain("} High tides at the quay");
  expect((await ao("save", file)).text).toMatch(/^Nothing to save: /u);
});

it("writes a line reworded and marked in one save, a kept word among the changed ones too", async () => {
  const file = await quay("Quay both.pptx");
  const on = await reworded(file, "The harbour opens at nine", "**Our harbour opens by nine**");
  expect([on.exit, on.runs.includes("Our harbour opens by nine|b")]).toEqual([0, true]);
  const off = await reworded(file, "**Low water falls at noon**", "High water falls by noon");
  expect([off.exit, off.runs.includes("High water falls by noon|")]).toEqual([0, true]);
  const now = await reread(file, 2);
  expect(now).toMatch(/• \*\*Our harbour opens by nine\*\*$/mu);
  expect(now).toMatch(/• High water falls by noon$/mu);
});
