// A card or a shape copied by a new line has the words typed for it, each paragraph and marked word in the look of
// its own, and none of the copied ones.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece, type GRun, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { generatedDeck, partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("line breaks", () => {
  const EMU = 914400;

  /** Slide 1 with a rounded tile of three paragraphs, 2.00 × 1.60 in at x 1.00 y 4.50 in. */
  const cardOn = (bytes: Uint8Array): Uint8Array =>
    partsRewritten(
      bytes,
      (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
      (xml) =>
        xml.replace(
          "</p:spTree>",
          `<p:sp><p:nvSpPr><p:cNvPr id="970" name="tile 970"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${EMU}" y="${4.5 * EMU}"/><a:ext cx="${2 * EMU}" cy="${1.6 * EMU}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr val="lt2"/></a:solidFill></p:spPr><p:txBody><a:bodyPr anchor="t"/><a:lstStyle/>${["brisk", "two wicks", "tin hood"].map((w) => `<a:p><a:r><a:rPr lang="en-US" sz="1400"/><a:t>${w}</a:t></a:r></a:p>`).join("")}</p:txBody></p:sp></p:spTree>`,
        ),
    );

  /** The paragraphs of each rounded card on slide 1 of the saved file, a line break shown as ↵, cards by first words. */
  function cardsIn(file: string): string[][] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    if (!opened.ok) throw new Error("the deck does not open");
    const deck = readDeck(opened.doc);
    const part = deck.ok ? deck.model.slides[0]?.part : undefined;
    const read = part === undefined ? undefined : partXml(opened.doc, part);
    if (read === undefined || !read.ok) throw new Error("no slide 1");
    return [...read.xml.text.matchAll(/<p:sp>(?:(?!<\/p:sp>).)*?prst="roundRect"(?:(?!<\/p:sp>).)*<\/p:sp>/gsu)].map(
      ([sp]) =>
        [...sp.matchAll(/<a:p>((?:(?!<\/a:p>).)*)<\/a:p>/gsu)].map(([, p]) =>
          (p ?? "").replace(/<a:br\b(?:[^>]*\/>|(?:(?!<\/a:br>).)*<\/a:br>)/gsu, "↵").replace(/<\/a:t>/gu, "").replace(/<[^>]+>/gu, ""),
        ),
    ).sort((a, b) => (a[0] ?? "").localeCompare(b[0] ?? ""));
  }

  /** The deck opened, with `added` written under slide 1's card, and saved: the save's receipt. */
  async function savedWith(file: string, added: readonly string[]): Promise<string> {
    expect((await ao("open", file)).exit).toBe(0);
    const path = slidePath(file, 1);
    const lines = readFileSync(path, "utf8").split("\n");
    const card = lines.findIndex((l) => /^\{[a-z0-9]+\} rounded rectangle · /u.test(l));
    expect(card).toBeGreaterThanOrEqual(0);
    let end = card + 1;
    while (/^ {2}/u.test(lines[end] ?? "")) end++;
    lines.splice(end, 0, ...added);
    writeFileSync(path, lines.join("\n"));
    return (await ao("save", file)).text;
  }

  it("writes ↵ in a new copied card's paragraphs as a line break, and the copy holds no copied words", async () => {
    const file = written("wick tiles.pptx", cardOn(generatedDeck("briefing.6")));
    const saved = await savedWith(file, [
      "rounded rectangle · x 4.00 y 4.50 w 2.00 h 1.60",
      "  steady",
      "  four wicks↵brass hood↵spare glass",
      "  oil can",
      "rounded rectangle · x 7.00 y 4.50 w 2.00 h 1.60: five wicks↵iron hood",
    ]);
    expect(saved).not.toMatch(/raw line break|Not written|not written/u);
    expect(cardsIn(file)).toEqual([
      ["brisk", "two wicks", "tin hood"],
      ["five wicks↵iron hood"],
      ["steady", "four wicks↵brass hood↵spare glass", "oil can"],
    ]);
    const again = await reread(file, 1);
    expect(again).toMatch(/^ {2}\{[a-z0-9]+\} four wicks↵brass hood↵spare glass$/mu);
  });

  it("says which copied words a new card keeps where a paragraph of its own is not written", async () => {
    const file = written("wick tiles.pptx", cardOn(generatedDeck("briefing.6")));
    const saved = await savedWith(file, [
      "rounded rectangle · x 4.00 y 4.50 w 2.00 h 1.60",
      "  steady",
      "  four <span> wicks",
      "  oil can",
    ]);
    expect(saved).toMatch(
      /its paragraph 2 set to "four <span> wicks"\. Not written, so the copy holds \{[a-z0-9]+\}'s "two wicks" there: /u,
    );
  });
});

describe("read back from the file", () => {
  const run = (text: string, bold = false): GRun => (bold ? { text, bold } : { text });

  const THEME = {
    name: "Office",
    colors: {
      ...{ dk1: "000000", lt1: "FFFFFF", dk2: "44546A", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31" },
      ...{ accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47" },
      ...{ hlink: "0563C1", folHlink: "954F72" },
    },
    major: "Calibri Light",
    minor: "Calibri",
  };

  /** One slide with a card at x 1.00 y 2.00 in, a paragraph for each of `paras`. */
  function cardDeck(paras: readonly (readonly GRun[])[]): string {
    const pieces: GPiece[] = [
      { kind: "shape", name: "Title 1", ph: { type: "title", idx: 0 }, body: { paras: [{ runs: [run("Bobbins")] }] } },
      {
        ...{ kind: "shape", name: "Card 2", geom: "roundRect", box: box(1, 2, 3.6, 1.8) },
        ...{ fill: { rgb: "F2E6D9" }, body: { paras: paras.map((runs) => ({ runs: [...runs] })) } },
      },
    ];
    const slides = [{ layout: "Title Only" as const, pieces }];
    return written(
      "Bobbins.pptx",
      writePptx({ title: "Bobbins", theme: THEME, sectionTitleSize: 40, charts: [], media: [], slides }),
    );
  }

  const COPY = "rounded rectangle · x 6.00 y 2.00 w 3.60 h 1.80";

  /** The lines under the card at x 6.00 in, each without its anchor. */
  const copyIn = (slide: string): string[] => {
    const lines = slide.split("\n");
    const from = lines.findIndex((l) => l.includes(COPY));
    const to = lines.findIndex((l, i) => i > from && !l.startsWith("  "));
    return lines
      .slice(from + 1, to)
      .filter((l) => !l.trimStart().startsWith("⚑"))
      .map((l) => l.replace(/\{[a-z0-9]+\} /u, ""));
  };

  it.each([
    ["a longer bold run", ["Dyed blue", "**Spun reels** sixty"]],
    ["a deeper level", ["Dyed blue", "  **Spun** forty reels"]],
  ])("writes %s as the copied card's line asks", async (_, asked) => {
    const file = cardDeck([[run("Dyed red")], [run("Spun", true), run(" forty reels")]]);
    await ao("open", file);
    pieceAdded(file, 1, [COPY, ...asked.map((l) => `  ${l}`)].join("\n"));
    const saved = await ao("save", file);
    expect(copyIn(await reread(file, 1)), saved.text).toEqual(asked.map((l) => `  ${l}`));
    expect(saved.exit, saved.text).toBe(0);
    expect((await ao("save", file)).text).toContain("Nothing to save: ");
  });

  it("names a copied card that is not added once, and says nothing of what the copy holds", async () => {
    const file = cardDeck([[run("Dyed red")], [run("Two reels")]]);
    await ao("open", file);
    pieceAdded(file, 1, `${COPY.replace("x 6.00", "x 20.00")}\n  Dyed blue\n  Two spools`);
    const saved = await ao("save", file);
    expect({ exit: saved.exit, said: saved.text.split("\n").filter((l) => l.includes(". Not written")) }).toEqual({
      exit: 1,
      said: [expect.stringMatching(/ would sit wholly off the slide, /u)],
    });
  });
});

describe("paragraphs that share a word", () => {
  /** One slide: a title and `piece`. */
  const deck = (piece: GPiece): Uint8Array =>
    writePptx({
      title: "Saggar crew",
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: "44546A",
          lt2: "E7E6E6",
          accent1: "4472C4",
          accent2: "ED7D31",
          accent3: "A5A5A5",
          accent4: "FFC000",
          accent5: "5B9BD5",
          accent6: "70AD47",
          hlink: "0563C1",
          folHlink: "954F72",
        },
        major: "Calibri Light",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Saggar crew" }] }] },
            },
            piece,
          ],
        },
      ],
      charts: [],
      media: [],
    });

  /** Each paragraph of the saved slide's `tag` that holds `words`: its words and its size in hundredths of a point. */
  function parasOf(file: string, words: string, tag = "p:sp"): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide1.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    const all = xml.matchAll(new RegExp(`<${tag}\\b[^>]*>.*?</${tag}>`, "gsu"));
    const piece = [...all].map((m) => m[0]).find((s) => s.includes(words)) ?? "";
    return [...piece.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) => {
      const text = [...p[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join("");
      return `${text} ${/sz="(\d+)"/u.exec(p[0])?.[1] ?? "?"}`;
    });
  }

  it("writes the second paragraph of a cell whose paragraphs share a word", async () => {
    const rows = [
      ["Hand", "Turn"],
      ["Saggar", "Early"],
    ];
    const hands: GPiece = { kind: "table", name: "Grid 2", box: box(1, 2, 8, 1.6), rows };
    const cell = /<a:p>(?:(?!<a:p>).)*?<a:t>Saggar<\/a:t>.*?<\/a:p>/su;
    const bytes = partsRewritten(
      deck(hands),
      (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
      (xml) => xml.replace(cell, (p) => `${p}${p.replace("Saggar", "Saggar setter")}`),
    );
    const file = written("Saggar hands.pptx", bytes);
    expect((await ao("open", file)).exit).toBe(0);
    edit(file, 1, /Saggar ¶ Saggar setter/u, (l) => l.replace("Saggar setter", "Wedger setter"));
    const out = (await ao("save", file)).text;
    expect(out).not.toContain("Not written");
    expect(out).not.toMatch(/is a table cell|this call takes/u);
    expect(parasOf(file, "Wedger", "a:tc").map((p) => p.replace(/ \S+$/u, ""))).toEqual([
      "Saggar",
      "Wedger setter",
    ]);
  });
});

describe("of a shape with no words", () => {
  /** One slide: a title and a filled rectangle with no text body, as a lane of a flow is drawn. */
  const deck = (): Uint8Array =>
    writePptx({
      title: "Slip flow",
      theme: {
        name: "Office",
        colors: {
          dk1: "000000",
          lt1: "FFFFFF",
          dk2: "44546A",
          lt2: "E7E6E6",
          accent1: "4472C4",
          accent2: "ED7D31",
          accent3: "A5A5A5",
          accent4: "FFC000",
          accent5: "5B9BD5",
          accent6: "70AD47",
          hlink: "0563C1",
          folHlink: "954F72",
        },
        major: "Calibri Light",
        minor: "Calibri",
      },
      sectionTitleSize: 40,
      slides: [
        {
          layout: "Title Only",
          pieces: [
            {
              kind: "shape",
              name: "Title 1",
              ph: { type: "title", idx: 0 },
              body: { paras: [{ runs: [{ text: "Slip flow" }] }] },
            },
            { kind: "shape", name: "Lane 2", geom: "rect", box: box(0.8, 2, 11.5, 1.2), fill: { rgb: "DCE6F0" } },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  /** The saved slide's shape that holds `words`: its preset, its fill, and its paragraphs' words. */
  function shapeOf(file: string, words: string): string {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide1.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    const sp = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]).find((s) => s.includes(words)) ?? "";
    const prst = /prst="(\w+)"/u.exec(sp)?.[1] ?? "none";
    const fill = /<a:solidFill><a:srgbClr val="(\w+)"/u.exec(sp)?.[1] ?? "none";
    const paras = [...sp.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) =>
      [...p[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join(""),
    );
    return `${prst} fill ${fill}: ${paras.join(" / ")}`;
  }

  async function opened(): Promise<string> {
    const file = written("Slip flow.pptx", deck());
    if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
    return file;
  }

  it("copies a rectangle with no words holding the words on its new line", async () => {
    const file = await opened();
    pieceAdded(file, 1, "rectangle · x 0.80 y 3.50 w 11.50 h 1.20: Slip lane");
    const out = (await ao("save", file)).text;
    expect(out).not.toContain("Not written");
    expect(out).toMatch(/a rectangle added, a copy of \{[a-z0-9]+\} at x 0\.80 y 3\.50 w 11\.50 h 1\.20: "Slip lane"/u);
    expect(shapeOf(file, "Slip lane")).toBe("rect fill DCE6F0: Slip lane");
    expect(await reread(file, 1)).toMatch(/^\{[a-z0-9]+\} rectangle · x 0\.80 y 3\.50 w 11\.50 h 1\.20 · .*: Slip lane$/mu);
  });
});

describe("a bold lead-in", () => {
  const RED = { rgb: "B03A2E" } as const;

  const GREY = { rgb: "5F6A6A" } as const;

  const card = (name: string, y: number, runs: readonly GRun[]): GPiece => ({
    kind: "shape",
    name,
    geom: "roundRect",
    box: box(1, y, 6, 0.9),
    fill: { rgb: "F2E6D9" },
    body: { paras: [{ runs }] },
  });

  /** Each run of the saved file's shape that holds `word`: its words, size, colour, face and marks. */
  function runsOf(file: string, word: string): string[] {
    const sp = deckPart(file, "ppt/slides/slide1.xml")
      .split("<p:sp>")
      .find((s) => s.replace(/<[^>]+>/gu, "").includes(word));
    return (sp?.match(/<a:r>.*?<\/a:r>/gsu) ?? []).map((r) =>
      [
        /<a:t>(.*?)<\/a:t>/su.exec(r)?.[1] ?? "",
        / sz="(\d+)"/u.exec(r)?.[1],
        /srgbClr val="(\w+)"/u.exec(r)?.[1],
        /<a:latin typeface="([^"]+)"/u.exec(r)?.[1],
        / b="1"/u.test(r) ? "bold" : undefined,
        / i="1"/u.test(r) ? "italic" : undefined,
        r.includes("hlinkClick") ? "link" : undefined,
      ]
        .filter((x) => x !== undefined)
        .join(" "),
    );
  }

  /** The deck of one card of `runs`, its line copied to y 4 with its words turned by `to`, saved. */
  async function copiedCard(runs: readonly GRun[], to: (line: string) => string): Promise<string> {
    const deck = smallDeck("Kiln rota", [{ layout: "Title Only", pieces: [titleOf("Kiln rota"), card("Card 2", 2, runs)] }]);
    const file = written("Kiln rota.pptx", deck);
    await ao("open", file);
    const path = slidePath(file, 1);
    const text = readFileSync(path, "utf8");
    const line = /^\{\w+\} rounded rectangle .*$/mu.exec(text)?.[0] ?? "";
    const copy = to(line.replace(/^\{\w+\} /u, "").replace(/ y [\d.]+/u, " y 4.00"));
    writeFileSync(path, text.replace(line, () => `${line}\n${copy}`));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(0);
    return file;
  }

  it("keeps a lead-in's bold on the copy's own lead-in", async () => {
    const runs = [
      { text: "Quern:", size: 20, bold: true, color: RED },
      { text: " two loads", size: 14, color: GREY },
    ];
    const file = await copiedCard(runs, (l) => l.replace("Quern:", "Sieve:").replace("two", "four"));
    expect(runsOf(file, "Sieve")).toEqual(["Sieve: 2000 B03A2E bold", " four loads 1400 5F6A6A"]);
  });
});
