// A number typed at the start of a new bullet's words, "2. ", is its words: written as typed, on a new slide and
// among a slide's bullets, reported written, and read back as the line was. The save after it has nothing to write.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Each paragraph's words in slide 2 of the saved file. */
function paragraphs(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) =>
    [...p[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(""),
  );
}

it("keeps the numbers typed on a new slide's bullets and on a bullet added among them", async () => {
  const file = written("Quillwort.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [`# slide · layout "${layout}"`, "title: Quillwort walk order", "content:", "  • 1. ponds", "  • 2. hedges", ""].join("\n"),
  );
  const made = await ao("save", file);
  expect(made.text).not.toMatch(/Not written/u);
  expect(paragraphs(file)).toEqual(expect.arrayContaining(["1. ponds", "2. hedges"]));
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  expect(lines.filter((l) => /^ {2}\{[a-z0-9]+\} • \d\. /u.test(l))).toHaveLength(2);
  const at = lines.findIndex((l) => l.endsWith("• 1. ponds"));
  lines.splice(at + 1, 0, "  • 2. meadows");
  writeFileSync(path, lines.join("\n").replace("• 2. hedges", "• 3. hedges"));
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/Not written/u);
  expect(s.text).toMatch(/^- slides\/\S+ line \d+: a line added after \{[a-z0-9]+\}: "2\. meadows"$/mu);
  expect(paragraphs(file)).toEqual(expect.arrayContaining(["1. ponds", "2. meadows", "3. hedges"]));
  const after = readFileSync(path, "utf8");
  expect(after.match(/meadows/gu)).toHaveLength(1);
  expect(after).toMatch(/^ {2}\{[a-z0-9]+\} • 2\. meadows$/mu);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
