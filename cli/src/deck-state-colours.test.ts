// Where a table's cells are coloured by their words, each word keeps its colour whatever a save does to its row, and
// a new row takes its word's.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { bodyRows, type Fills, rowsPut, stateDeck } from "./testing/state-table.ts";

afterEach(removeCopies);

describe("words with a colour each", () => {
  const FILLS: Fills = { halted: "C0392B on FFEE99", slow: "F6B26B", fine: "93C47D" };

  const LIFTS = ["ref | lift | state", "g-4 | north mast | halted", "g-6 | tail winch | halted", "g-2 | long jib | slow", "g-3 | hook block | slow", "g-1 | slew ring | fine"];

  const bare = (line: string): string => line.replace(/\{[a-z0-9]+\} /gu, "");

  describe("a table whose cells are coloured by their words", () => {
    it("gives new rows in place of deleted ones the colours their words had before the save", async () => {
      const file = await stateDeck([LIFTS], FILLS);
      const taken: string[] = [];
      rowsPut(file, 2, /\} halted \|$/u, (l) => {
        taken.push(bare(l).replace("| g-", "| h-"));
        return [];
      });
      rowsPut(file, 2, /\} g-1 \|/u, (l) => [l, ...taken]);
      const s = await ao("save", file);
      expect(s.text).toMatch(/row added: "h-6 \| tail winch \| halted", "halted" filled C0392B, words FFEE99, as the row of "g-4" had it before this save$/mu);
      expect(bodyRows(file, 2)).toEqual([
        "g-2 | long jib | slow F6B26B",
        "g-3 | hook block | slow F6B26B",
        "g-1 | slew ring | fine 93C47D",
        "h-4 | north mast | halted C0392B on FFEE99",
        "h-6 | tail winch | halted C0392B on FFEE99",
      ]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("gives a new row the colours its word has in another table, where its own table lacks the word", async () => {
      const file = await stateDeck([LIFTS, ["ref | lift | state", "g-5 | rope drum | fine"]], FILLS);
      rowsPut(file, 3, /\} g-5 \|/u, (l) => [l, "  | g-9 | cab glass | halted |"]);
      const s = await ao("save", file);
      expect(s.text).toMatch(/row added: "g-9 \| cab glass \| halted", "halted" filled C0392B, words FFEE99, as in the row of "g-4" in table \{[a-z0-9]+\} of slides\/02-/u);
      expect(bodyRows(file, 3)).toEqual(["g-5 | rope drum | fine 93C47D", "g-9 | cab glass | halted C0392B on FFEE99"]);
    });

    it("puts a cell whose word changes in its new word's colours, two that change places too", async () => {
      const file = await stateDeck([LIFTS], FILLS);
      rowsPut(file, 2, /\} g-1 \|/u, (l) => [l.replace(" fine |", " halted |")]);
      rowsPut(file, 2, /\} g-6 \|/u, (l) => [l.replace(" halted |", " fine |")]);
      const s = await ao("save", file);
      expect(s.text).toMatch(/\{[a-z0-9]+\} filled C0392B, words FFEE99, as in the row of "g-4"$/mu);
      expect(s.text).toMatch(/\{[a-z0-9]+\} filled 93C47D, as the row of "g-1" had it before this save$/mu);
      expect(bodyRows(file, 2)).toEqual([
        "g-4 | north mast | halted C0392B on FFEE99",
        "g-6 | tail winch | fine 93C47D",
        "g-2 | long jib | slow F6B26B",
        "g-3 | hook block | slow F6B26B",
        "g-1 | slew ring | halted C0392B on FFEE99",
      ]);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("names the fill and the words' colour it takes off, in a line that puts both back", async () => {
      const file = await stateDeck([LIFTS], FILLS);
      rowsPut(file, 2, /\} g-6 \|/u, (l) => [l.replace(" halted |", " scrapped |")]);
      const s = await ao("save", file);
      expect(s.text).toContain('without the fill C0392B and the words\' colour FFEE99 it had as "halted": no other cell says "scrapped"');
      const [fills = "", inks = ""] = /to keep them, write `(cell fills [^`·]*) · (cell text [^`]*)` on the table's line$/mu.exec(s.text)?.slice(1) ?? [];
      const path = slidePath(file, 2);
      const kept = readFileSync(path, "utf8").replace(" · cell fills ", ` · ${fills}, `).replace(" · cell text ", ` · ${inks}, `);
      writeFileSync(path, kept);
      expect((await ao("save", file)).exit).toBe(0);
      expect(bodyRows(file, 2)[1]).toBe("g-6 | tail winch | scrapped C0392B on FFEE99");
    });

    it("puts a row copied with its anchors in its new word's colours, and keeps the copied row's for a word no cell has", async () => {
      const file = await stateDeck([LIFTS, ["ref | lift | state", "g-5 | rope drum | fine", "g-7 | cab glass | slow"]], FILLS);
      let row = "";
      rowsPut(file, 3, /\} g-7 \|/u, (l) => {
        row = l;
        return [l];
      });
      const copy = (l: string, ref: string, state: string): string => l.replace(/ g-\d \|/u, ` ${ref} |`).replace(/ [a-z]+ \|$/u, ` ${state} |`);
      rowsPut(file, 2, /\} g-1 \|/u, (l) => [l, copy(l, "g-8", "halted"), copy(l, "g-9", "scrapped"), copy(row, "h-1", "fine"), copy(row, "h-2", "scrapped")]);
      const s = await ao("save", file);
      expect(bodyRows(file, 2).slice(4)).toEqual([
        "g-1 | slew ring | fine 93C47D",
        "g-8 | slew ring | halted C0392B on FFEE99",
        "g-9 | slew ring | scrapped 93C47D",
        "h-1 | cab glass | fine 93C47D",
        "h-2 | cab glass | scrapped F6B26B",
      ]);
      expect(s.text).toMatch(/"halted" filled C0392B, words FFEE99, as in the row of "g-4"$/mu);
      expect(s.text).toMatch(/"scrapped" filled 93C47D, as the row of "g-1", which its line copies$/mu);
      expect(s.text).not.toMatch(/with no fill/u);
      expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    });

    it("puts a whole row in the colour of the row with its new word, where each row is one colour", async () => {
      const rows = ["lift | state", "north mast | halted", "tail winch | slow", "long jib | slow"];
      const file = await stateDeck([rows], { halted: "C0392B", "north mast": "C0392B", slow: "F6B26B", "tail winch": "F6B26B", "long jib": "F6B26B" });
      rowsPut(file, 2, /\} long jib \|/u, (l) => [l.replace(" slow |", " halted |")]);
      const s = await ao("save", file);
      expect(s.text).toMatch(/the row of \{[a-z0-9]+\} filled C0392B, as in the row of "north mast"$/mu);
      expect(bodyRows(file, 2)).toEqual(["north mast C0392B | halted C0392B", "tail winch F6B26B | slow F6B26B", "long jib C0392B | halted C0392B"]);
    });
  });

  describe("a cell that keeps its colours though its words change", () => {
    it("keeps them where its new words hold the old, and where it alone is marked among names", async () => {
      const file = await stateDeck([LIFTS, ["lift | rigger", "north mast | odo", "tail winch | orsk", "long jib | vint"]], { ...FILLS, orsk: "FFFF00" });
      rowsPut(file, 2, /\} g-2 \|/u, (l) => [l.replace(" slow |", " slow, gale |")]);
      rowsPut(file, 3, /\} tail winch \|/u, (l) => [l.replace(" orsk |", " orske |")]);
      expect((await ao("save", file)).exit).toBe(0);
      expect(bodyRows(file, 2)[2]).toBe("g-2 | long jib | slow, gale F6B26B");
      expect(bodyRows(file, 3)[1]).toBe("tail winch | orske FFFF00");
    });
  });
});

describe("new rows under a bold header", () => {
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
});

describe("another row put first", () => {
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
});
