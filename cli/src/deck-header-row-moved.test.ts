// The header row's line of a deck's table moved under another row's: the row now first is the header the table marks,
// so it takes the old header's own fill, words' colour and weight, the old one those of the body's rows, and the
// receipt names the new header. A table that marks no header moves the row with its own look.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** A deck whose slide 2 holds a table of herbs whose line ends in `facts`. */
async function herbs(name: string, facts: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  writeFileSync(
    join(`${file}.ao`, "slides", "01a.md"),
    [
      '# slide · layout "Title Only"',
      "title: Herb rows",
      `table · x 1.00 y 2.50 w 8.00 h 2.00${facts}`,
      "  | Herb | Trays |",
      "  | Lovage | 12 |",
      "  | Betony | 30 |",
      "  | Campion | 7 |",
      "",
    ].join("\n"),
  );
  expect((await ao("save", file)).exit).toBe(0);
  return file;
}

/** Slide 2's table rows in the saved file: each one's words, and its first cell's own fill, words' colour and weight. */
function rows(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  return [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].map((m) => {
    const words = [...m[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(" | ");
    const cell = /<a:tc\b.*?<\/a:tc>/su.exec(m[0])?.[0] ?? "";
    const [props = "", run = ""] = [/<a:tcPr\b.*<\/a:tcPr>/su.exec(cell)?.[0], /<a:rPr\b.*?<\/a:rPr>/su.exec(cell)?.[0]];
    const colour = (x: string): string => /srgbClr val="([0-9A-F]{6})"/u.exec(x)?.[1] ?? "none";
    return `${words}: ${colour(props)}, ${colour(run)}${/ b="1"/u.test(run) ? ", bold" : ""}`;
  });
}

/** Row `from` of the table's lines, from 0 for its header, put at place `to`. */
function moved(file: string, from: number, to: number): void {
  const path = slidePath(file, 2);
  const lines = readFileSync(path, "utf8").split("\n");
  const first = lines.findIndex((l) => l.startsWith("  | {"));
  const [line] = lines.splice(first + from, 1);
  lines.splice(first + to, 0, line ?? "");
  writeFileSync(path, lines.join("\n"));
}

const OWN = " · cell fills row 1 5B2C6F · cell text row 1 FFE0A0";

it("puts the row now first in the header's own look and the old header in the body's", async () => {
  const file = await herbs("Lovage rows.pptx", OWN);
  expect(rows(file)[0]).toBe("Herb | Trays: 5B2C6F, FFE0A0");
  moved(file, 0, 1);
  const s = await ao("save", file);
  expect(s.exit).toBe(0);
  expect(rows(file)).toEqual([
    "Lovage | 12: 5B2C6F, FFE0A0",
    "Herb | Trays: none, none",
    "Betony | 30: none, none",
    "Campion | 7: none, none",
  ]);
  expect(s.text).toContain(`the table's header row is now "Lovage | 12", in the header's look`);
});

it("gives the old header the fill the body's rows have, and its own weight to the row above it", async () => {
  const file = await herbs(
    "Betony rows.pptx",
    " · cell fills row 1 5B2C6F, row 2 FFF4E0, row 3 FFF4E0, row 4 E0F4FF · cell text row 1 FFE0A0, row 2 303030, row 3 303030, row 4 303030",
  );
  const bold = (xml: string): string => xml.replace(/<a:tr\b.*?<\/a:tr>/su, (tr) => tr.replace(/<a:rPr\b/gu, `<a:rPr b="1"`));
  await ao("close", file);
  const strong = written("Betony bold.pptx", partsRewritten(new Uint8Array(readFileSync(file)), (d) => d.slides.slice(1, 2).map((x) => x.part), bold));
  expect((await ao("open", strong)).exit).toBe(0);
  moved(strong, 3, 0);
  expect((await ao("save", strong)).exit).toBe(0);
  expect(rows(strong)).toEqual([
    "Campion | 7: 5B2C6F, FFE0A0, bold",
    "Herb | Trays: FFF4E0, 303030",
    "Lovage | 12: FFF4E0, 303030",
    "Betony | 30: FFF4E0, 303030",
  ]);
});

it("moves a first row with its own look where the table marks no header", async () => {
  const file = await herbs("Campion rows.pptx", `${OWN} · no header row marked`);
  moved(file, 0, 1);
  const s = await ao("save", file);
  expect(rows(file).slice(0, 2)).toEqual(["Lovage | 12: none, none", "Herb | Trays: 5B2C6F, FFE0A0"]);
  expect(s.text).toContain('row moved after the row of "Lovage": "Herb | Trays"');
  expect(s.text).not.toContain("header row is now");
});
