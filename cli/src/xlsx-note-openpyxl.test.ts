// A note on a workbook that openpyxl wrote a note into (testing/other-tools.py made it): the part that draws the notes
// binds its prefixes on each shape alone, under names of its own, ns0 to ns3. A shape that counts on v:, o: and x: there
// makes a part no parser reads, and Excel does not open the file.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { runAo } from "./cli.ts";
import { copied, removeCopies, written } from "./testing/files.ts";
import { packageOf, textOf, unread } from "./testing/parts-read.ts";

afterEach(removeCopies);

const NO_RENDERER = { PATH: "" };
const VML = "/xl/drawings/commentsDrawing1.vml" as PartName;
const MADE = join(import.meta.dirname, "testing", "openpyxl-note.xlsx");

/** The file with its drawing part's text through `edit`. */
function drawnAs(edit: (vml: string) => string): string {
  const r = replaceParts(packageOf(MADE), [{ part: VML, bytes: new TextEncoder().encode(edit(vmlOf(MADE))) }]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return written("Crates.xlsx", savePackage(r.doc));
}

const vmlOf = (file: string): string => textOf(packageOf(file), VML);

async function saved(file: string, edit: (sheet: string) => string): Promise<void> {
  await runAo(["open", file], NO_RENDERER);
  const at = join(`${file}.ao`, "sheets/Crates.md");
  writeFileSync(at, edit(readFileSync(at, "utf8")));
  const r = await runAo(["save", file], NO_RENDERER);
  expect(r.exit, r.text).toBe(0);
}

const sheetOf = (file: string): string => readFileSync(join(`${file}.ao`, "sheets/Crates.md"), "utf8");
const withNote = (sheet: string): string =>
  sheet.replace(/^( {2}note on A2.*)$/mu, "$1\n  note on B2 by Store desk: Weigh them");

describe("a note added to a workbook openpyxl wrote", () => {
  it("leaves a file whose every part reads, with both notes", async () => {
    const file = copied(MADE, "Crates.xlsx");
    await saved(file, withNote);
    expect(unread(file)).toEqual([]);
    expect(sheetOf(file)).toContain("note on A2 by Store desk: Count again");
    expect(sheetOf(file)).toContain("note on B2 by Store desk: Weigh them");
    expect(vmlOf(file).match(/<v:shape [^>]*xmlns:v="urn:schemas-microsoft-com:vml"/gu)).toHaveLength(1);
  });

  it("brings the kind of shape it is drawn as to a part that has none", async () => {
    const file = drawnAs((vml) => vml.replace(/<ns2:shapetype[\s\S]*?<\/ns2:shapetype>/u, ""));
    expect(vmlOf(file)).not.toContain('id="_x0000_t202"');
    await saved(file, withNote);
    expect(unread(file)).toEqual([]);
    expect(vmlOf(file).match(/ id="_x0000_t202"/gu)).toHaveLength(1);
  });

  it("goes into a part that holds no shape yet", async () => {
    const file = drawnAs(() => "<xml/>");
    await saved(file, withNote);
    expect(unread(file)).toEqual([]);
    expect(vmlOf(file)).toMatch(/^<xml><v:shapetype .*<x:Row>1<\/x:Row><x:Column>1<\/x:Column>.*<\/xml>$/su);
  });

  it("stands beside rows put in above it, and goes with its line", async () => {
    const file = copied(MADE, "Crates.xlsx");
    await saved(file, withNote);
    await saved(file, (t) => t.replace(/^(A1: Shelf|1 \| Shelf.*)$/mu, "insert 1 row after 1\n$1"));
    expect(unread(file)).toEqual([]);
    await saved(file, (t) => t.replace(/^ {2}note on B3.*\n/mu, ""));
    expect(unread(file)).toEqual([]);
    expect(sheetOf(file)).toContain("note on A3 by Store desk: Count again");
    expect(vmlOf(file)).not.toContain("<v:shape ");
  });
});
