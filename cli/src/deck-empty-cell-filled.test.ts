// Words written into an empty cell of a table that stands look as the words beside them do: the look most cells of its
// column have, else of its row. They take no size, side or colour of their own that no other cell has, so the table's
// line in the folder stays as it was.
import { readFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml, replaceParts, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

const END = '<a:endParaRPr lang="en-GB" dirty="0"/>';

/** The run and paragraph properties of a cell, by its row and column from 0. */
type Look = (row: number, column: number) => { readonly rPr?: string; readonly pPr?: string };

/**
 * A deck another program wrote, three slides of it with a table of `rows`, plain cells but for `look`; an empty cell holds
 * an end mark alone.
 */
async function standing(rows: readonly (readonly string[])[], look: Look = () => ({})): Promise<string> {
  const typed = rows.map((r) => `  | ${r.map((c) => c || "x").join(" | ")} |`).join("\n");
  const slide = `# slide · layout "Title Only"\ntitle: Stalls\ntable · x 1.00 y 2.00 w 8.00 h 3.00:\n${typed}`;
  const { file } = await newDeck(slide, slide, slide);
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const wide = rows[0]?.length ?? 1;
  const plain = (part: PartName): { part: PartName; text: string } => {
    const read = partXml(opened.doc, part);
    if (read?.ok !== true) throw new Error(`${part} does not read`);
    let n = 0;
    const text = read.xml.text.replace(/<a:tc>.*?<\/a:tc>/gsu, () => {
      const [r, c] = [Math.floor(n / wide), n % wide];
      n++;
      const { rPr = "", pPr = "" } = look(r, c);
      const words = rows[r]?.[c] ?? "";
      const run = words === "" ? "" : `<a:r><a:rPr lang="en-GB"${rPr} dirty="0"/><a:t>${words}</a:t></a:r>`;
      return `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${words === "" ? "" : pPr}${run}${END}</a:p></a:txBody><a:tcPr/></a:tc>`;
    });
    return { part, text };
  };
  const r = replaceParts(opened.doc, [2, 3, 4].map((k) => plain(`/ppt/slides/slide${k}.xml` as PartName)));
  if (!r.ok) throw new Error(r.refusal.reason);
  const out = written("Stalls.pptx", savePackage(r.doc));
  expect((await ao("open", out)).exit).toBe(0);
  return out;
}

const tableLine = (file: string): string =>
  readFileSync(slidePath(file, 2), "utf8").split("\n").find((l) => /\} table \d/u.test(l)) ?? "";

/** The cell that holds `words`, as the slide has it. */
const cellOf = (file: string, words: string): string =>
  slideXml(file, 2).match(/<a:tc>.*?<\/a:tc>/gsu)?.find((c) => c.includes(`>${words}<`)) ?? "";

/** The empty cell of the row that starts with `first` given these words. */
const fill = (file: string, first: string, words: string): void =>
  edit(file, 2, new RegExp(`\\} ${first} \\|`, "u"), (l) => l.replace(/(\| \{[a-z0-9]+\}) +(?=\||$)/u, `$1 ${words} `));

describe("a name written into an empty cell of a table", () => {
  it("has no look of its own where the other cells have none, and the table's line stays as it was", async () => {
    const file = await standing([["North", "South"], ["Hazel", "Medlar"], ["Quince", ""]]);
    const was = tableLine(file);
    fill(file, "Quince", "Spruce");
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(tableLine(file)).toBe(was);
    expect(cellOf(file, "Spruce")).not.toMatch(/ sz=| algn=| b=|solidFill|latin|<a:bu/u);
  });

  it("has the size and side most cells of its column have, not those of the cell nearest it", async () => {
    const file = await standing([["Name", "Oars"], ["Hazel", "4"], ["Medlar", "6"], ["Finch", "late"], ["Quince", ""]], (r, c) =>
      r === 0 ? { rPr: ' sz="1600"' } : c === 0 ? { rPr: ' sz="1400"' } : r === 3 ? { rPr: ' sz="1100" i="1"' } : { rPr: ' sz="1200"', pPr: '<a:pPr algn="r"/>' },
    );
    fill(file, "Quince", "8");
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(cellOf(file, "8")).toMatch(/<a:pPr[^>]* algn="r"/u);
    expect(cellOf(file, "8")).toContain('sz="1200"');
    expect(cellOf(file, "8")).not.toContain('i="1"');
  });

  it("has its row's look where its column holds no other words", async () => {
    const file = await standing([["Name", "Oars", "Note"], ["Hazel", "4", ""], ["Medlar", "6", ""]], (r) => (r === 0 ? {} : { rPr: ' sz="1300"' }));
    fill(file, "Hazel", "Early");
    const s = await ao("save", file);
    expect(s.exit, s.text).toBe(0);
    expect(cellOf(file, "Early")).toContain('sz="1300"');
  });
});
