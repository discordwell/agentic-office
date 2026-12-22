// Where two theme colours share a hex, words given that hex in their line are written as their class's own theme
// colour, not as the first slot of that hex, so a fresh read names no departure a viewer cannot see. A hex of another
// slot than the class's is still written as that slot, and its departure named.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, edit, rereadAsMade } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** The theme colour or hex each run of the slide's paragraph that holds `words` is written in. */
function runColours(file: string, words: string): string[] {
  const o = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const x = o.ok ? partXml(o.doc, "/ppt/slides/slide1.xml") : undefined;
  const xml = x?.ok === true ? x.xml.text : "";
  const para = [...xml.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((m) => m[0]).find((p) => p.includes(words)) ?? "";
  return [...para.matchAll(/<a:solidFill><a:(?:schemeClr|srgbClr) val="(\w+)"/gu)].map((m) => m[1] ?? "");
}

/** A starter deck's cover with a kicker (its class colour accent2), then accent1 and accent2 set to one hex. */
async function rebranded(kicker: string): Promise<string> {
  const file = written("Wintering list.pptx", new Uint8Array());
  rmSync(file);
  await ao("new", file);
  edit(file, 1, /^\{[a-z0-9]+\} kicker · /u, (l) => `${l.trimEnd()} Oarsmen's notice`);
  edit(file, 1, /^\{[a-z0-9]+\} title · /u, (l) => `${l.trimEnd()} Wintering list`);
  expect((await ao("save", file)).exit).toBe(0);
  const theme = join(`${file}.ao`, "theme.md");
  writeFileSync(
    theme,
    readFileSync(theme, "utf8").replace("accent1 1F5C8A", "accent1 C05A1F").replace("accent2 E08A2E", "accent2 C05A1F"),
  );
  edit(file, 1, /^\{[a-z0-9]+\} kicker · /u, (l) => l.replace(/ · fits/u, ` · fits · words ${kicker} on 14304A`));
  expect((await ao("save", file)).text).not.toContain("Not written");
  return file;
}

it("writes a hex its class's theme colour shares as that colour, with no departure named", async () => {
  const file = await rebranded("C05A1F");
  // The class's accent2, stated or left to the class.
  expect(runColours(file, "notice").filter((c) => c !== "accent2")).toEqual([]);
  expect(await rereadAsMade(file, 1)).not.toMatch(/⚑ in colour accent1 where/u);
});

it("still names words set to another theme colour than their class's", async () => {
  const file = await rebranded("2E8C7E");
  expect(runColours(file, "notice")).toEqual(["accent3"]);
  expect(await rereadAsMade(file, 1)).toMatch(/⚑ in colour accent3 where the deck's .+ in colour accent2/u);
});
