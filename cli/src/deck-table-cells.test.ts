// A cell takes the words typed for it, in as many paragraphs, and they look as the words beside them.
import { copyFileSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import {
  DEFAULT_LIMITS,
  openPackage,
  partXml,
  replaceParts,
  savePackage,
} from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, slideXml } from "./testing/new-deck.ts";

afterEach(removeCopies);

describe("a cell with an empty paragraph", () => {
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
  });
});

describe("more paragraphs or fewer", () => {
  /** A deck whose slide 2 holds a table at 14 pt, its second row's words in a colour of their own. */
  async function herbs(name: string, cell: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    writeFileSync(
      join(`${file}.ao`, "slides", "01a.md"),
      [
        '# slide · layout "Title Only"',
        "title: Herb rows",
        "table · x 1.00 y 2.50 w 8.00 h 2.00 · text 14 pt · cell text row 2 A03050",
        "  | Herb | Where |",
        `  | Lovage | ${cell} |`,
        "  | Betony | Bank |",
        "",
      ].join("\n"),
    );
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** The XML of each paragraph of slide 2's cell in row `r` and column `c`, from 0. */
  function parasIn(file: string, r: number, c: number): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide2.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    const row = [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)][r]?.[0] ?? "";
    const cell = [...row.matchAll(/<a:tc\b.*?<\/a:tc>/gsu)][c]?.[0] ?? "";
    return [...cell.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((m) => m[0]);
  }

  const wordsOf = (p: string): string => [...p.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1]).join("");

  const lovage = (file: string, from: string, to: string): void =>
    edit(file, 2, /^ {2}\| \{[a-z0-9]+\} Lovage /u, (l) => l.replace(from, to));

  it("writes a second paragraph in the look of the first, which stays as it was", async () => {
    const file = await herbs("Lovage beds.pptx", "Bank");
    const [had] = parasIn(file, 1, 1);
    lovage(file, " Bank |", " Bank ¶ Ditch |");
    const s = await ao("save", file);
    expect(s.exit).toBe(0);
    expect(s.text).toMatch(/\}: "Bank" → "Bank ¶ Ditch"$/mu);
    const now = parasIn(file, 1, 1);
    expect(now[0]).toBe(had);
    const run = (p = ""): string => /<a:r>.*<\/a:r>/su.exec(p)?.[0] ?? "";
    expect(run(now[1])).toBe(run(had).replace("Bank", "Ditch"));
    expect(await reread(file, 2)).toMatch(/^ {2}\| \{[a-z0-9]+\} Lovage \| \{[a-z0-9]+\} Bank ¶ Ditch \|$/mu);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
  });

  it("takes away the paragraph the line leaves out, and writes one between beside one reworded", async () => {
    const file = await herbs("Lovage moved.pptx", "Bank ¶ Ditch ¶ Wall");
    expect(parasIn(file, 1, 1).map(wordsOf)).toEqual(["Bank", "Ditch", "Wall"]);
    const [bank, , wall] = parasIn(file, 1, 1);
    lovage(file, " Bank ¶ Ditch ¶ Wall |", " Bank ¶ Wall |");
    expect((await ao("save", file)).exit).toBe(0);
    expect(parasIn(file, 1, 1)).toEqual([bank, wall]);
    lovage(file, " Bank ¶ Wall |", " North bank ¶ **Gate** ¶ Wall |");
    expect((await ao("save", file)).exit).toBe(0);
    expect(parasIn(file, 1, 1).map(wordsOf)).toEqual(["North bank", "Gate", "Wall"]);
    expect(await reread(file, 2)).toContain(" North bank ¶ **Gate** ¶ Wall |");
    lovage(file, " North bank ¶ **Gate** ¶ Wall |", " Wall |");
    expect((await ao("save", file)).exit).toBe(0);
    expect(parasIn(file, 1, 1)).toEqual([wall]);
  });
});

describe("in a row copied", () => {
  /** A deck whose slide 2 holds a table with a cell of two paragraphs and one with a line break. */
  async function beds(name: string): Promise<string> {
    const file = written(name, new Uint8Array());
    rmSync(file);
    expect((await ao("new", file)).exit).toBe(0);
    const lines = [
      '# slide · layout "Title Only"',
      "title: Herb beds",
      "table · x 1.00 y 2.50 w 8.00 h 1.20",
      "  | Herbs | Plants |",
      "  | Lovage ¶ Betony | 4↵12 |",
    ];
    writeFileSync(join(`${file}.ao`, "slides", "01a.md"), `${lines.join("\n")}\n`);
    expect((await ao("save", file)).exit).toBe(0);
    return file;
  }

  /** Each cell of a paragraph, its words with ↵ for a line break: a table's rows, of every table in the slide's part. */
  function cellsIn(file: string, slide: number): string[][][] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${slide}.xml`) : null;
    const xml = read?.ok === true ? read.xml.text : "";
    const all = (s: string, tag: string): string[] =>
      [...s.matchAll(new RegExp(`<a:${tag}(?: [^>]*)?>.*?</a:${tag}>`, "gsu"))].map((m) => m[0]);
    const words = (p: string): string =>
      [...p.matchAll(/<a:t>([^<]*)<\/a:t>|<a:br\b/gu)].map((m) => m[1] ?? "↵").join("");
    return all(xml, "tr").map((row) => all(row, "tc").map((cell) => all(cell, "p").map(words)));
  }

  const HEAD = [["Herbs"], ["Plants"]];

  const ROW = [["Lovage", "Betony"], ["4↵12"]];

  const BED = /^ {2}\| \{[a-z0-9]+\} Lovage /u;

  const bare = (l: string): string => l.replace(/\{[a-z0-9]+\} /gu, "");

  it("writes a row copied from the one above it with its paragraphs and breaks, anchors kept or not", async () => {
    const file = await beds("herb rows.pptx");
    edit(file, 2, BED, (l) => [l, bare(l), l].join("\n"));
    expect((await ao("save", file)).exit).toBe(0);
    expect(cellsIn(file, 2)).toEqual([HEAD, ROW, ROW, ROW]);
  });

  it("writes words changed in a cell of two paragraphs on a copied slide, and a paragraph more", async () => {
    const file = await beds("herb slides.pptx");
    const from = slidePath(file, 2);
    const [one, two] = ["02a.md", "02b.md"].map((x) => join(`${file}.ao`, "slides", x)) as [string, string];
    copyFileSync(from, one);
    copyFileSync(from, two);
    const typed = (path: string, words: string): void =>
      writeFileSync(path, readFileSync(path, "utf8").replace("Lovage ¶ Betony", words));
    typed(one, "Lovage ¶ Tansy");
    typed(two, "Quince ¶ Betony ¶ Medlar");
    expect((await ao("save", file)).exit).toBe(0);
    expect(cellsIn(file, 2)).toEqual([HEAD, ROW]);
    expect([cellsIn(file, 3), cellsIn(file, 4)]).toEqual([
      [HEAD, [["Lovage", "Tansy"], ["4↵12"]]],
      [HEAD, [["Quince", "Betony", "Medlar"], ["4↵12"]]],
    ]);
  });
});

describe("a new cell's size", () => {
  /** Each cell of slide 2's table as the file holds it: its words and every size it states, by row. */
  function cellsOf(file: string): { readonly words: string; readonly sizes: string[] }[][] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const read = partXml(opened.doc, "/ppt/slides/slide2.xml");
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<a:tr\b[\s\S]*?<\/a:tr>/gu)].map((r) =>
      [...r[0].matchAll(/<a:tc\b[\s\S]*?<\/a:tc>/gu)].map((c) => ({
        words: [...c[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1]).join(""),
        sizes: [...c[0].matchAll(/ sz="(\d+)"/gu)].map((s) => s[1] ?? ""),
      })),
    );
  }

  /** Slide 2's file with `edit` applied to its lines, saved; the save's exit. */
  async function saved(file: string, edit: (lines: string[]) => string[]): Promise<number> {
    const path = slidePath(file, 2);
    writeFileSync(path, edit(readFileSync(path, "utf8").split("\n")).join("\n"));
    return (await ao("save", file)).exit;
  }

  it("gives a save's new cells the table's size, which a letter typed into one later takes", async () => {
    const file = written("Bisque firing.pptx", new Uint8Array());
    rmSync(file);
    await ao("new", file);
    const lines = [
      '# slide · layout "Title and Content"',
      "title: Bisque firing",
      "content: table",
      "  | duty | Thrower | Fettler |",
      "  | mix slip | R | I |",
      "  | dry ware | I | R |",
    ];
    writeFileSync(join(`${file}.ao`, "slides", "02.md"), `${lines.join("\n")}\n`);
    expect((await ao("save", file)).exit).toBe(0);
    // The table set to 14 pt, then a column and an empty row added, then a letter typed into each new empty cell.
    expect(
      await saved(file, (ls) =>
        ls.map((l) => l.replace(/(table 3 × 3 · .*? · table style "[^"]+")/u, "$1 · text 14 pt")),
      ),
    ).toBe(0);
    expect(
      await saved(file, (ls) =>
        ls.flatMap((l) => {
          if (!l.startsWith("  | {")) return [l];
          const cell = l.includes("duty") ? " Glazer |" : "  |";
          const row = l.includes("dry ware") ? ["  | load shelves |  |  |  |"] : [];
          return [`${l}${cell}`, ...row];
        }),
      ),
    ).toBe(0);
    expect(
      await saved(file, (ls) =>
        ls.map((l) =>
          l.includes("mix slip")
            ? l.replace(/\{([a-z0-9]+)\}  \|$/u, "{$1} C |")
            : l.includes("load shelves")
              ? l.replace(/\| \{([a-z0-9]+)\}  \| \{/u, "| {$1} A | {")
              : l,
        ),
      ),
    ).toBe(0);
    const rows = cellsOf(file);
    const typed = rows.flat().filter((c) => c.words === "C" || c.words === "A");
    expect({
      typed: typed.map((c) => c.words).sort(),
      sizes: [...new Set(typed.flatMap((c) => c.sizes))],
      each: typed.every((c) => c.sizes.length > 0),
    }).toEqual({ typed: ["A", "C"], sizes: ["1400"], each: true });
  });
});

describe("an empty cell filled", () => {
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

  /** The cell that holds `words`, as the slide has it. */
  const cellOf = (file: string, words: string): string =>
    slideXml(file, 2).match(/<a:tc>.*?<\/a:tc>/gsu)?.find((c) => c.includes(`>${words}<`)) ?? "";

  /** The empty cell of the row that starts with `first` given these words. */
  const fill = (file: string, first: string, words: string): void =>
    edit(file, 2, new RegExp(`\\} ${first} \\|`, "u"), (l) => l.replace(/(\| \{[a-z0-9]+\}) +(?=\||$)/u, `$1 ${words} `));

  describe("a name written into an empty cell of a table", () => {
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
  });
});
