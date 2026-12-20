// A deck `ao new` made has no core properties part, yet deck.md offers its title, author and language: a save that
// sets them makes the part as ECMA-376 Part 2 gives it and as PowerPoint writes one, /docProps/core.xml with its
// content type and a relationship from the package root, and the values read back at the next open.
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { ao } from "./testing/deck-folder.ts";
import { copied, removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const CORE_TYPE = "application/vnd.openxmlformats-package.core-properties+xml";
const CORE_REL = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";

/** A part's markup of the deck on disk, "" when it has none. */
function partOf(file: string, name: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error(opened.refusal.detail);
  const read = partXml(opened.doc, name);
  return read?.ok === true ? read.xml.text : "";
}

/** A new deck with deck.md's property lines set as `set` gives them. */
async function newDeckWith(set: Readonly<Record<string, string>>): Promise<string> {
  const file = written("Plover tally.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const at = join(`${file}.ao`, "deck.md");
  let text = readFileSync(at, "utf8");
  for (const [key, value] of Object.entries(set))
    text = text.replace(new RegExp(`^${key}: *$`, "mu"), `${key}: ${value}`);
  writeFileSync(at, text);
  return file;
}

describe("a new deck's title", () => {
  it("is written into a core properties part the save makes", async () => {
    const file = await newDeckWith({
      title: "Plover Tally on the Shingle",
      author: "Ivo Quillan",
    });
    const saved = await ao("save", file);
    expect(saved.text).not.toMatch(/Not written/u);
    expect(saved.exit).toBe(0);
    const core = partOf(file, "/docProps/core.xml");
    expect(core).toContain("<dc:title>Plover Tally on the Shingle</dc:title>");
    expect(core).toContain("<dc:creator>Ivo Quillan</dc:creator>");
    expect(core).toMatch(
      /^<\?xml[^>]*\?>\s*<cp:coreProperties xmlns:cp="http:\/\/schemas\.openxmlformats\.org\/package\/2006\/metadata\/core-properties" xmlns:dc="http:\/\/purl\.org\/dc\/elements\/1\.1\/"/u,
    );
    expect(partOf(file, "/[Content_Types].xml")).toContain(
      `<Override PartName="/docProps/core.xml" ContentType="${CORE_TYPE}"/>`,
    );
    expect(partOf(file, "/_rels/.rels")).toMatch(
      new RegExp(`Type="${CORE_REL}" Target="docProps/core\\.xml"`, "u"),
    );
    expect((await ao("close", file)).exit).toBe(0);
  });

  it("reads back at the next open, with the language", async () => {
    const file = await newDeckWith({ title: "Plover Tally", language: "en-GB" });
    expect((await ao("save", file)).exit).toBe(0);
    const copy = copied(file, "Copy.pptx");
    await ao("open", copy);
    const deck = readFileSync(join(`${copy}.ao`, "deck.md"), "utf8");
    expect(deck).toMatch(/^title: Plover Tally$/mu);
    expect(deck).toMatch(/^language: en-GB$/mu);
  });
});
