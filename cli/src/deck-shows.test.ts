// What a deck's folder shows that the package held alone, on generated decks: every place the file holds some words, a
// piece's language and text size, a table's column widths, where words are drawn near a slide's edge, a title's last
// word kept on its line by a no-break space, a piece's alt title, a table's cell colours as drawn and its merged cells,
// and a shape that draws nothing.
import { readFileSync, writeFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck, type PieceModel } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, reread, slidePath } from "./testing/deck-folder.ts";
import {
  altTitleOn,
  blankShapeOn,
  cellLooksOn,
  generatedDeck,
  hangingBulletOn,
  langOn,
  runLookOn,
  tallTableOn,
} from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { framedSquarePng } from "./testing/png.ts";

afterEach(removeCopies);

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
  it("shows a piece's language where it is not the deck's", async () => {
    const file = written("Deck.pptx", langOn(generatedDeck("briefing.6"), 2, "fr-FR"));
    await ao("open", file);
    expect(
      /^\{[a-z0-9]+\} title\b[^\n]* · language fr-FR\b/mu.test(
        readFileSync(slidePath(file, 2), "utf8"),
      ),
    ).toBe(true);
  });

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

  it("shows where a text box's words are drawn when they are near the slide's edge", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    edit(
      file,
      2,
      /^notes \{/u,
      (l) => `text box · x 0.04 y 6.80 w 4.00 h 0.50: Near the edge\n${l}`,
    );
    await ao("save", file);
    const line = readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .find((l) => l.endsWith(": Near the edge"));
    expect(/ · words drawn at x 0\.1\d [^·]*, 0\.1\d in from the left edge/u.test(line ?? "")).toBe(
      true,
    );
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

  it("names, in the receipt, where a piece it moved is drawn near the slide's edge", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    edit(file, 2, /^notes \{/u, (l) => `text box · x 1.00 y 6.80 w 4.00 h 0.50: Moved later\n${l}`);
    await ao("save", file);
    edit(file, 2, /: Moved later$/u, (l) => l.replace(/ x [\d.]+ /u, " x 0.04 "));
    const save = await ao("save", file);
    const lines = save.text.split("\n");
    const at = lines.indexOf("What it moved or sized, drawn near an edge:");
    expect({
      section: at >= 0,
      box: / \{[a-z0-9]+\} text box: words drawn at x 0\.1\d [^;]*, 0\.1\d in from the left edge/u.test(
        lines[at + 1] ?? "",
      ),
    }).toEqual({ section: true, box: true });
  });

  it("counts a bullet that hangs left of its words where the words are drawn", async () => {
    // Box at x 0.05, inset 0.10, words at 0.40 after a bullet that hangs from 0.15.
    const file = written("Deck.pptx", hangingBulletOn(generatedDeck("briefing.6"), 2));
    await ao("open", file);
    const line = readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .find((l) => l.includes("Hanging bullet"));
    expect(/ · words drawn at x 0\.15 [^·]*, 0\.15 in from the left edge/u.test(line ?? "")).toBe(
      true,
    );
  });

  it("counts a bullet from marL when the paragraph indents its words, not from the words' indent", async () => {
    // PowerPoint draws the bullet at the lesser of marL and marL + indent: here at the box's inset, 0.15 in.
    const deck = hangingBulletOn(generatedDeck("briefing.6"), 2, { marL: 0, indent: 0.07 });
    const file = written("Deck.pptx", deck);
    await ao("open", file);
    const line = readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .find((l) => l.includes("Hanging bullet"));
    const near = / · words drawn at x ([\d.]+) [^·]*, ([\d.]+) in from the left edge/u;
    expect(near.exec(line ?? "")?.slice(1)).toEqual(["0.15", "0.15"]);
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

  it("takes, for a new chart, the legend of a chart the deck holds", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.12"));
    await ao("open", file);
    edit(
      file,
      5,
      /^notes \{/u,
      (l) =>
        `chart column · x 1.00 y 4.60 w 5.00 h 2.40\n  categories: A · B\n  series "Riders": 10 · 20\n${l}`,
    );
    const save = await ao("save", file);
    const after = await reread(file, 5);
    expect({ head: head(save.text), legend: /^ {2}legend: bottom$/mu.test(after) }).toEqual({
      head: "Saved Deck.pptx: 1 change written.",
      legend: true,
    });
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

  it("offers a no-break space when a title's last line is one word", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    edit(file, 2, /^\{[a-z0-9]+\} title\b/u, (l) => l.replace(/ w [\d.]+ /u, " w 4.50 "));
    await ao("save", file);
    const flag = readFileSync(slidePath(file, 2), "utf8")
      .split("\n")
      .find((l) => l.includes("⚑ title's last line is one word"));
    expect(flag?.includes("⍽ (a no-break space) for the space before it")).toBe(true);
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

describe("what an accessibility check reads of a slide", () => {
  it("shows a cell's fill as drawn, a table's merged cells and a shape that draws nothing", async () => {
    const file = written("Deck.pptx", blankShapeOn(cellLooksOn(generatedDeck("briefing.6"), 4), 4));
    await ao("open", file);
    const text = readFileSync(slidePath(file, 4), "utf8");
    const table = /^\{[a-z0-9]+\} content · table\b.*$/mu.exec(text)?.[0] ?? "";
    const fills = / · cell fills ([^·]*)/u.exec(table)?.[1]?.trim() ?? "";
    const blank = text.split("\n").find((l) => l.includes(" · x 1.00 y 1.00 w 2.00 h 1.00")) ?? "";
    expect({
      white: /\{[a-z0-9]+\} 808080\b/u.test(fills),
      slot: /\{[a-z0-9]+\} [0-9A-F]{6} \(bg1\)/u.test(fills),
      merged: / · merged cells \{[a-z0-9]+\} across 2 columns\b/u.test(table),
      blank: blank.includes(" · draws nothing"),
    }).toEqual({ white: true, slot: true, merged: true, blank: true });
  });
});
