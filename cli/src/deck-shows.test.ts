// The folder shows what the file holds and a person would ask about: figures with their cell, fonts, widths, alt text
// and where words are drawn.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { type PieceModel, readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { altTitleOn, generatedDeck, runLookOn, tallTableOn } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck } from "./testing/new-deck.ts";
import { said, withShapes } from "./testing/planted-deck.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

describe("shown", () => {
  const head = (text: string): string => text.split("\n")[0] ?? "";

  /** Slide n's top-level pieces in the file on disk, as the deck's own model reads them. */
  function piecesOf(file: string, n: number): readonly PieceModel[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const deck = opened.ok ? readDeck(opened.doc) : null;
    return deck?.ok === true ? (deck.model.slides[n - 1]?.pieces ?? []) : [];
  }

  describe("ao find on a deck", () => {
    it("names the slide line and the chart's own workbook cell that hold a figure", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.12"));
      await ao("open", file);
      const value =
        /^ {2}series "[^"]*": ([\d.]+) /mu.exec(readFileSync(slidePath(file, 6), "utf8"))?.[1] ?? "";
      const found = await ao("find", file, value);
      const lines = found.text.split("\n");
      expect({
        exit: found.exit,
        line: lines.some((l) => /^- slides\/06-[a-z0-9]+\.md line \d+: series "/u.test(l)),
        book: lines.some((l) => l.includes("own workbook") && l.includes(`"${value}"`)),
      }).toEqual({ exit: 0, line: true, book: true });
    });
  });

  describe("a piece's runs and autofit", () => {
    it("shows a font the theme does not name, letter spacing, and the line spacing an autofit took off", async () => {
      const file = written("Deck.pptx", runLookOn(generatedDeck("briefing.6"), 2));
      await ao("open", file);
      const line =
        readFileSync(slidePath(file, 2), "utf8")
          .split("\n")
          .find((l) => l.endsWith(": Set in another face")) ?? "";
      expect({
        font: / · font Cambria\b/u.test(line),
        spacing: line.includes(" · letter spacing -0.37 pt"),
        cut: line.includes(" · line spacing cut 20% to fit"),
      }).toEqual({ font: true, spacing: true, cut: true });
    });
  });

  describe("a piece's facts", () => {
    it("shows a table's column widths and writes new ones", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await ao("open", file);
      const table = /^\{[a-z0-9]+\} content · table\b/u;
      edit(
        file,
        4,
        table,
        (l) => `${l.replace(/ · widths [\d., ]+ in/u, "")} · widths 4.00, 2.50, 2.50, 2.50 in`,
      );
      const save = await ao("save", file);
      const after = (await reread(file, 4)).split("\n").find((l) => table.test(l)) ?? "";
      expect({
        head: head(save.text),
        widths: after.includes(" · widths 4.00, 2.50, 2.50, 2.50 in"),
      }).toEqual({
        head: "Saved Deck.pptx: 1 change written.",
        widths: true,
      });
    });

    it("shows a table's rows' height where its frame is taller than they are drawn", async () => {
      // The frame is 1.00 in taller than the rows the plant left as they were.
      const file = written("Deck.pptx", tallTableOn(generatedDeck("briefing.6"), 4));
      await ao("open", file);
      const line =
        /^\{[a-z0-9]+\} content · table\b.*$/mu.exec(readFileSync(slidePath(file, 4), "utf8"))?.[0] ??
        "";
      const rows = Number(/ · rows ([\d.]+) in high\b/u.exec(line)?.[1]);
      const frame = Number(/ h ([\d.]+)/u.exec(line)?.[1]);
      expect({ rows: rows > 0, taller: frame - rows > 0.9 }).toEqual({ rows: true, taller: true });
    });

    it("shows where a picture's ink is when its frame is near the slide's edge", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      // 100 pixels, ink from pixel 20 to 79: a fifth of the frame is blank on each side.
      writeFileSync(join(dirname(file), "code.png"), framedSquarePng(100, 20, 79));
      await ao("open", file);
      const width = Number(
        /^slide size: ([\d.]+) × /mu.exec(readFileSync(`${file}.ao/deck.md`, "utf8"))?.[1],
      );
      const x = (width - 1).toFixed(2);
      edit(
        file,
        2,
        /^notes \{/u,
        (l) => `picture · x ${x} y 3.00 w 1.00 h 1.00: code.png\n  alt: A square code\n${l}`,
      );
      const save = await ao("save", file);
      const line = readFileSync(slidePath(file, 2), "utf8")
        .split("\n")
        .find((l) => / picture\b.* · x [\d.]+ y 3\.00 w 1\.00 h 1\.00/u.test(l));
      expect({
        head: save.text.split("\n")[0],
        ink: / · drawn 0\.00 in from the right edge; its ink at x [\d.]+ y 3\.20 w 0\.60 h 0\.60, 0\.20 in from the right edge/u.test(
          line ?? "",
        ),
        line,
      }).toMatchObject({ head: "Saved Deck.pptx: 1 change written.", ink: true });
    });

    it("aligns a new table's figures as the deck's table aligns its own", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await ao("open", file);
      edit(
        file,
        2,
        /^notes \{/u,
        (l) => `table · x 1.00 y 5.00 w 6.00 h 1.00\n  | Fund | Change |\n  | Parks | 4.5% |\n${l}`,
      );
      await ao("save", file);
      const table = piecesOf(file, 2).find((p) => p.table !== null);
      const figure = table?.table?.rows[1]?.cells[1]?.text.paragraphs[0]?.props.align;
      expect({ made: table !== undefined, right: figure === "r" }).toEqual({
        made: true,
        right: false,
      });
    });

    it("offers a no-break space where a title's lines part a figure from its word", async () => {
      const { file } = await newDeck(
        '# slide · layout "Title Only"\ntitle: The pier opens to every boat in the old harbour by 14 August at noon',
      );
      expect(readFileSync(slidePath(file, 2), "utf8")).toContain(
        '⚑ title breaks "14 August" across lines: ⍽ (a no-break space) for the space inside it',
      );
    });
  });

  /** The alt-text titles (p:cNvPr title) slide n's XML holds. */
  function titlesOn(file: string, n: number): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const deck = readDeck(opened.doc);
    const part = deck.ok ? deck.model.slides[n - 1]?.part : undefined;
    const xml = part === undefined ? undefined : partXml(opened.doc, part);
    if (xml === undefined || !xml.ok) throw new Error(`slide ${n} does not read`);
    return [...xml.xml.text.matchAll(/<p:cNvPr\b[^>]*\stitle="([^"]*)"/gu)].map((m) => m[1] ?? "");
  }

  describe("a piece's alt title", () => {
    it("shows the title a screen reader may speak with the alt text, writes a new one and takes one out", async () => {
      const file = written("Deck.pptx", altTitleOn(generatedDeck("briefing.6"), 2, "Old title"));
      await ao("open", file);
      const title = /^ {2}alt title: /u;
      const shown = /^ {2}alt title: Old title$/mu.test(readFileSync(slidePath(file, 2), "utf8"));
      if (shown) edit(file, 2, title, () => "  alt title: Nouveau titre");
      const first = await ao("save", file);
      const written1 = titlesOn(file, 2);
      if (shown) edit(file, 2, title, () => "");
      await ao("save", file);
      expect({ shown, exit: first.exit, first: written1, second: titlesOn(file, 2) }).toEqual({
        shown: true,
        exit: 0,
        first: ["Nouveau titre"],
        second: [],
      });
    });
  });
});

describe("near an edge", () => {
  describe("ao look --near", () => {
    it("lists the pieces whose words lie within the distance of an edge, and no other", async () => {
      const file = written("Deck.pptx", generatedDeck("briefing.6"));
      await ao("open", file);
      pieceAdded(file, 3, "text box · x 0.05 y 3.00 w 3.00 h 0.40: Close to the left");
      await ao("save", file);
      const near = await ao("look", file, "--near", "0.3", "--pages", "3");
      const box = /^(\{[a-z0-9]{6}\}) text box · [^\n]*: Close to the left$/mu.exec(
        readFileSync(slidePath(file, 3), "utf8"),
      )?.[1];
      const named = near.text.split("\n").filter((l) => l.startsWith("- "));
      // Each distance a line names is past the edge or under the 0.3 in asked.
      const within = (l: string): boolean =>
        [...l.matchAll(/([\d.]+) in (from|past) the \w+ edge/gu)].every(
          (m) => m[2] === "past" || Number(m[1]) < 0.3,
        ) && / in (?:from|past) the \w+ edge/u.test(l);
      expect({
        exit: near.exit,
        within: named.length > 0 && named.every(within),
        box: named.some(
          (l) => box !== undefined && l.includes(box) && / from the left edge/u.test(l),
        ),
      }).toEqual({ exit: 0, within: true, box: true });
    });
  });
});

describe("a table's words in rows grown taller", () => {
  const emu = (inches: number): number => Math.round(inches * 914_400);

  const para = (words: string): string =>
    words === ""
      ? '<a:p><a:endParaRPr lang="en-US" sz="1800"/></a:p>'
      : `<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${words}</a:t></a:r></a:p>`;

  const cell = (words: readonly string[], anchor: string, more = ""): string =>
    `<a:tc${more}><a:txBody><a:bodyPr/><a:lstStyle/>${words.map(para).join("")}</a:txBody><a:tcPr anchor="${anchor}"/></a:tc>`;

  const row = (h: number, cells: string): string => `<a:tr h="${emu(h)}">${cells}</a:tr>`;

  /** A table 0.10 in from the left edge, its top at 2.00 in, so its line says where its words are drawn. */
  const table = (columns: number, height: number, rows: string): string =>
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="41" name="Moorings"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${emu(0.1)}" y="${emu(2)}"/><a:ext cx="${emu(3 * columns)}" cy="${emu(height)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${`<a:gridCol w="${emu(3)}"/>`.repeat(columns)}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`;

  /** The top and height of the words the table's line says, in inches. */
  async function drawn(shape: string): Promise<{ y: number; h: number }> {
    const line = said(await withShapes(shape));
    const m = /table [^\n]* words drawn at x [\d.]+ y (-?[\d.]+) w [\d.]+ h ([\d.]+), /u.exec(line);
    if (m === null) throw new Error(`the table's line says no place of its words: ${line}`);
    return { y: Number(m[1]), h: Number(m[2]) };
  }

  describe("the words of a table near an edge", () => {
    it("stand at the foot of a row grown past the height it declares, under the cell's empty lines", async () => {
      const at = await drawn(table(1, 0.4, row(0.4, cell(["", "", "", "", "Moorings let"], "b"))));
      // Five lines of 18 pt are 1.5 in high, so the row runs from 2.00 to 3.60 in; its words are the last line.
      expect(at.y).toBeGreaterThan(3.1);
      expect(at.y + at.h).toBeCloseTo(3.55, 1);
    });

    it("stand in the middle of the rows their cell spans", async () => {
      const under = row(1, cell([""], "t", ' vMerge="1"') + cell([""], "t"));
      const first = row(1, cell(["Moorings let"], "ctr", ' rowSpan="3"') + cell([""], "t"));
      const at = await drawn(table(2, 3, first + under + under));
      expect(at.y + at.h / 2).toBeCloseTo(3.5, 1);
    });
  });
});
