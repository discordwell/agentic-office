// New rows written under a header whose words are bold by their own runs, the body rows all replaced, take the body
// rows' look, not the header's: they are written plain, reported written, and the folder holds each row once.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose slide 2 holds a table of two jobs, its header's runs bold by their own run properties. */
async function jobs(): Promise<string> {
  const file = written("Pochard.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const theme = readFileSync(join(`${file}.ao`, "theme.md"), "utf8");
  const layout = /^- "([^"]+)": title, content · /mu.exec(theme)?.[1] ?? "";
  writeFileSync(
    join(`${file}.ao`, "slides/01a.md"),
    [
      `# slide · layout "${layout}"`,
      "title: Pochard pond jobs",
      "content:",
      "  table",
      "  | job | who | due |",
      "  | net the sluice | ivo | 3 may |",
      "  | rake the margin | una | 4 may |",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  await ao("close", file);
  // As a deck made in PowerPoint often has it: the header's runs bold by their own properties, the body's plain.
  const bold = partsRewritten(
    readFileSync(file),
    (d) => [d.slides[1]?.part].filter((p) => p !== undefined),
    (xml) =>
      xml.replace(/<a:tr\b.*?<\/a:tr>/gsu, (row, at: number) => {
        const rPr = at === xml.indexOf("<a:tr") ? '<a:rPr lang="en-GB" sz="1400" b="1"/>' : '<a:rPr lang="en-GB" sz="1400"/>';
        return row.replace(/<a:r>(?:<a:rPr[^>]*\/>|<a:rPr\b.*?<\/a:rPr>)?<a:t>/gsu, `<a:r>${rPr}<a:t>`);
      }),
  );
  writeFileSync(file, bold);
  await ao("open", file);
  return file;
}

/** Each row of slide 2's table in the saved file: its words, and whether a run of it is bold. */
function rows(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].map((m) => {
    const words = [...m[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(" | ");
    return `${words}${/<a:rPr\b[^>]*\bb="1"/u.test(m[0]) ? " bold" : ""}`;
  });
}

it("writes new body rows under a bold header in the body's look, reported written, each line once", async () => {
  const file = await jobs();
  expect(rows(file)).toEqual(["job | who | due bold", "net the sluice | ivo | 3 may", "rake the margin | una | 4 may"]);
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const body = lines.flatMap((l, i) => (/^ {2}\| \{[a-z0-9]+\} (?!\*\*)/u.test(l) && !/ job \|/u.test(l) ? [i] : []));
  const news = ["  | dredge the inlet | ola | 6 may |", "  | cut the reeds | ivo | 7 may |", "  | oil the paddle | una | 8 may |"];
  lines.splice(body[0] ?? 0, body.length, ...news);
  writeFileSync(path, lines.join("\n"));
  const s = await ao("save", file);
  expect(s.text).not.toMatch(/Not written/u);
  expect(s.text).toMatch(/^Saved Pochard\.pptx: 5 changes written\.$/mu);
  expect(rows(file)).toEqual([
    "job | who | due bold",
    "dredge the inlet | ola | 6 may",
    "cut the reeds | ivo | 7 may",
    "oil the paddle | una | 8 may",
  ]);
  const folder = readFileSync(path, "utf8");
  expect(folder.match(/dredge the inlet/gu)).toHaveLength(1);
  expect(folder).not.toMatch(/\*\*dredge/u);
  expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
});
