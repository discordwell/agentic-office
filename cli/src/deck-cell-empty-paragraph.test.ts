// A table cell that holds an empty paragraph beside its words, first, last, between two or among several: its fill,
// its text colour and its words are written as for any cell, and its paragraphs stay as they were, the empty ones too.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const EMPTY = '<a:p><a:endParaRPr lang="en-US"/></a:p>';

/** The cell's paragraphs as XML: its own paragraph `p`, empty ones, and one of other words. */
const FORMS = {
  last: (p: string) => `${p}${EMPTY}`,
  around: (p: string) => `${EMPTY}${p}${EMPTY}`,
  several: (p: string) => `${p}${EMPTY}${EMPTY}${EMPTY}`,
  between: (p: string) => `${p}${EMPTY}${p.replace(/<a:t>[^<]*<\/a:t>/u, "<a:t>Ferry</a:t>")}`,
} as const;

/** Slide 4's table with its first body row's first cell ("Transit") holding its paragraphs in `form`. */
function deckWith(form: keyof typeof FORMS): Uint8Array {
  return partsRewritten(
    generatedDeck("briefing.6"),
    (d) => [d.slides[3]?.part].filter((p) => p !== undefined),
    (xml) => {
      const row = xml.indexOf("<a:tr", xml.indexOf("<a:tr") + 1);
      const from = xml.indexOf("<a:p>", row);
      const to = xml.indexOf("</a:p>", from) + "</a:p>".length;
      return `${xml.slice(0, from)}${FORMS[form](xml.slice(from, to))}${xml.slice(to)}`;
    },
  );
}

/** The first body row's first cell in the file: its paragraphs' words, and its fill and text colour. */
function cellOf(file: string): { paras: string[]; fill: string | null; ink: string | null } {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide4.xml") : undefined;
  const xml = read?.ok === true ? read.xml.text : "";
  const row = xml.indexOf("<a:tr", xml.indexOf("<a:tr") + 1);
  const cell = xml.slice(row, xml.indexOf("</a:tc>", row));
  const paras = [...cell.matchAll(/<a:p>([\s\S]*?)<\/a:p>/gu)].map((m) =>
    [...(m[1] ?? "").matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]).join(""),
  );
  const fill =
    /<a:tcPr\b[\s\S]*?<a:solidFill><a:srgbClr val="([0-9A-F]{6})"/u.exec(cell)?.[1] ?? null;
  const ink =
    /<a:rPr\b[^>]*>\s*<a:solidFill><a:srgbClr val="([0-9A-F]{6})"/u.exec(cell)?.[1] ?? null;
  return { paras, fill, ink };
}

/** The number of rows slide 4's table has in the file. */
function rowsOf(file: string): number {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide4.xml") : undefined;
  return read?.ok === true ? (read.xml.text.match(/<a:tr\b/gu) ?? []).length : 0;
}

/** Slide 4's row line of the cell, in its folder, put as the lines `to` gives for it. */
function rowLines(file: string, to: (line: string) => string[]): void {
  const lines = readFileSync(slidePath(file, 4), "utf8").split("\n");
  const k = lines.findIndex((l) => /^ {2}\| \{[a-z0-9]+\} [^|]*Transit/u.test(l));
  const out = [...lines.slice(0, k), ...to(lines[k] ?? ""), ...lines.slice(k + 1)];
  writeFileSync(slidePath(file, 4), out.join("\n"));
}

const TABLE = / content · table 4 × 4 · /u;
const notWritten = (text: string): string[] =>
  text.split("\n").filter((l) => /^- slides\/\S+ line \d+: .*not written/iu.test(l));

describe("a cell with an empty paragraph", () => {
  for (const form of Object.keys(FORMS) as (keyof typeof FORMS)[])
    it(`takes a fill, a text colour and new words with its empty paragraph ${form}`, async () => {
      const file = written("Turnip rows.pptx", deckWith(form));
      await ao("open", file);
      const text = readFileSync(slidePath(file, 4), "utf8");
      const cell = /\| \{([a-z0-9]+)\} [^|]*Transit[^|]*\|/u.exec(text)?.[1] ?? "";
      const before = cellOf(file).paras;
      const colours = ` · cell fills {${cell}} 595959 · cell text {${cell}} FFFF00`;
      edit(file, 4, TABLE, (l) => l.replace(/ · widths /u, `${colours} · widths `));
      edit(file, 4, new RegExp(`^ {2}\\| \\{${cell}\\} `, "u"), (l) =>
        l.replace(/(\{[a-z0-9]+\} [^|]*?)Transit/u, "$1Tramway"),
      );
      const save = await ao("save", file);
      const after = cellOf(file);
      expect({
        notWritten: notWritten(save.text),
        filled: save.text.includes(`{${cell}} filled with 595959`),
        fill: after.fill,
        ink: after.ink,
        paras: after.paras,
      }).toEqual({
        notWritten: [],
        filled: true,
        fill: "595959",
        ink: "FFFF00",
        paras: before.map((p, i) => (i === before.indexOf("Transit") ? "Tramway" : p)),
      });
    });

  for (const form of ["last", "around"] as const) {
    it(`is deleted with its row with its empty paragraph ${form}`, async () => {
      const file = written("Turnip rows.pptx", deckWith(form));
      await ao("open", file);
      rowLines(file, () => []);
      const save = await ao("save", file);
      expect({ notWritten: notWritten(save.text), rows: rowsOf(file) }).toEqual({
        notWritten: [],
        rows: 3,
      });
    });

    it(`names a row added below it with its empty paragraph ${form}`, async () => {
      const file = written("Turnip rows.pptx", deckWith(form));
      await ao("open", file);
      rowLines(file, (l) => [l, "  | Kestrel | 9 | 8 | 7 |"]);
      const save = await ao("save", file);
      expect({ notWritten: notWritten(save.text), rows: rowsOf(file) }).toEqual({
        notWritten: [],
        rows: 5,
      });
    });
  }
});
