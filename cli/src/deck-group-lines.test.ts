// A line typed among or beside a group's own is read by where it stands: a new box in a gap of the group, or a copy
// of the group drawn in the order of the lines.
import { readFileSync, writeFileSync } from "node:fs";
import { box, type GPiece, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

describe("a new box in a gap inside it", () => {
  const rect = (name: string, at: [number, number, number, number], fill: string): GPiece => ({
    kind: "shape",
    name,
    box: box(...at),
    geom: "rect",
    fill: { rgb: fill },
  });

  const tick = (text: string, y: number): GPiece => ({
    kind: "shape",
    name: `tick ${text}`,
    textBox: true,
    box: box(0.9, y, 0.7, 0.36),
    body: { paras: [{ runs: [{ text, size: 12 }], align: "r" }], autofit: "none" },
  });

  const MEMBERS: readonly GPiece[] = [
    rect("rung 0", [1.7, 6.0, 9.0, 0.01], "BBBBBB"),
    tick("0", 5.82),
    rect("rung 50", [1.7, 4.5, 9.0, 0.01], "BBBBBB"),
    tick("50", 4.32),
    rect("rung 100", [1.7, 3.0, 9.0, 0.01], "BBBBBB"),
    tick("100", 2.82),
    rect("column tamsk", [2.5, 4.2, 1.2, 1.8], "3A7D44"),
    rect("column orvel", [5.5, 3.6, 1.2, 2.4], "3A7D44"),
    rect("column pelly", [8.5, 3.3, 1.2, 2.7], "3A7D44"),
  ];

  const deck = (): Uint8Array =>
    writePptx({
      title: "Tamsk counts",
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
              body: { paras: [{ runs: [{ text: "Tamsk counts" }] }] },
            },
            { kind: "group", name: "tamsk counts", box: box(0.9, 2.82, 9.8, 3.19), children: MEMBERS },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  async function opened(): Promise<{ file: string; path: string; text: string }> {
    const file = written("Tamsk counts.pptx", deck());
    if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
    const path = slidePath(file, 1);
    return { file, path, text: readFileSync(path, "utf8") };
  }

  /** The slide's file with `line` written before its notes line. */
  const withLine = (text: string, line: string): string => text.replace(/^notes /mu, `${line}\nnotes `);

  /** The ⚑ lines under the line holding `words`. */
  function flagsOf(path: string, words: string): string[] {
    const lines = readFileSync(path, "utf8").split("\n");
    const at = lines.findIndex((l) => l.endsWith(words));
    const under = lines.slice(at + 1);
    return under.slice(0, under.findIndex((l) => !l.startsWith("  ⚑")));
  }

  it("puts no overlap ⚑ on a new text box in a gap inside a group's frame", async () => {
    const { file, path, text } = await opened();
    writeFileSync(path, withLine(text, "text box · x 3.90 y 5.00 w 1.20 h 0.36: between columns"));
    const out = await ao("save", file);
    expect(out.text).toContain("a text box added");
    expect(flagsOf(path, ": between columns").filter((l) => l.includes("overlapping"))).toEqual([]);
  });

  it("keeps the overlap ⚑ of a new text box across a column's edge", async () => {
    const { file, path, text } = await opened();
    writeFileSync(path, withLine(text, "text box · x 2.00 y 5.00 w 1.20 h 0.36: across a column"));
    await ao("save", file);
    expect(flagsOf(path, ": across a column")).toContainEqual(
      expect.stringMatching(/^ {2}⚑ in front of group "tamsk counts" \{[a-z0-9]+\}, overlapping it by /u),
    );
  });
});

describe("the group copied whole", () => {
  const card = (name: string, x: number, text: string): GPiece => ({
    kind: "shape",
    name,
    geom: "roundRect",
    box: box(x, 4, 2.2, 1.2),
    fill: { rgb: "F2E6D9" },
    body: { paras: [{ runs: [{ text }] }] },
  });

  const PAIR: GPiece = { kind: "group", name: "Pair", box: box(1, 4, 5.2, 1.2), children: [card("Card 3", 1, "Bisque"), card("Card 4", 4, "Raku")] };

  /** The first word of each of slide 1's pieces in the saved file, back to front: a group's, its first member's. */
  const drawn = (file: string): string[] =>
    [...deckPart(file, "ppt/slides/slide1.xml").matchAll(/<p:(sp|grpSp)>.*?<\/p:\1>/gsu)].map((m) => /<a:t>(\w+)/u.exec(m[0])?.[1] ?? "");

  type Row = "trug" | "pair" | "copy" | "slip";

  /** Slide 1's lines under its title in the order given: a box and a group that stand, the group's copy, a new box. */
  async function put(anchors: boolean, order: readonly Row[]): Promise<string> {
    const file = written("Kiln.pptx", smallDeck("Kiln", [{ layout: "Title Only", pieces: [titleOf("Kiln"), boxOf("TextBox 2", 2, "Trug"), PAIR] }]));
    await ao("open", file);
    const path = slidePath(file, 1);
    const lines = readFileSync(path, "utf8").split("\n");
    const at = (find: RegExp): number => lines.findIndex((l) => find.test(l));
    const [trug, pair] = [at(/: Trug$/u), at(/ group "Pair"/u)];
    const end = lines.findIndex((l, i) => i > pair && !l.startsWith("  "));
    const group = lines.slice(pair, end);
    const copy = group.map((l) => l.replace(/^(\{\w+\} group .* y )[\d.]+/u, "$15.60").replace("Bisque", "Saggar"));
    const blocks: Readonly<Record<Row, readonly string[]>> = {
      trug: [lines[trug] ?? ""],
      pair: group,
      copy: anchors ? copy : copy.map((l) => l.replace(/\{\w+\} ?/gu, "")),
      slip: ["text box · x 8.00 y 3.00 w 3.00 h 0.60: Slip"],
    };
    lines.splice(Math.min(trug, pair), end - Math.min(trug, pair), ...order.flatMap((k) => blocks[k]));
    writeFileSync(path, lines.join("\n"));
    const saved = await ao("save", file);
    expect(saved.exit, saved.text).toBe(0);
    expect((await ao("save", file)).text).toMatch(/^Nothing to save/u);
    return file;
  }

  const WORD: Readonly<Record<Row, string>> = { trug: "Trug", pair: "Bisque", copy: "Saggar", slip: "Slip" };

  const orders: readonly (readonly Row[])[] = [
    ["trug", "slip", "copy", "pair"],
    ["copy", "slip", "trug", "pair"],
  ];

  describe.each([
    ["with its anchors", true],
    ["without anchors", false],
  ] as const)("a group's copy %s is drawn where its lines stand", (_, anchors) => {
    it.each(orders.map((o) => [o.join(", "), o] as const))("%s", async (_name, order) => {
      expect(drawn(await put(anchors, order))).toEqual(["Kiln", ...order.map((k) => WORD[k])]);
    });
  });
});

describe("a copy after a piece written in two forms", () => {
  /** One slide: a title, a rounded step box, a wide panel to its right, and a note under the panel. */
  const deck = (): Uint8Array =>
    writePptx({
      title: "Pugmill order",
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
              body: { paras: [{ runs: [{ text: "Pugmill order" }] }] },
            },
            {
              kind: "shape",
              name: "Sieve 2",
              geom: "roundRect",
              box: box(1, 2.3, 1.6, 0.8),
              fill: { rgb: "D9E8F5" },
              line: { rgb: "1F4E79" },
              body: { paras: [{ runs: [{ text: "sieve the marl", size: 12 }] }] },
            },
            { kind: "shape", name: "Panel 3", geom: "rect", box: box(5, 2, 6, 4), fill: { rgb: "F4E3C1" } },
            {
              kind: "shape",
              name: "Note 4",
              textBox: true,
              box: box(5, 6.2, 6, 0.5),
              body: { paras: [{ runs: [{ text: "two passes a batch", size: 12 }] }] },
            },
          ],
        },
      ],
      charts: [],
      media: [],
    });

  /** The saved slide's pieces back to front, each by the first words it holds, or its name where it holds none. */
  function drawn(file: string): string[] {
    const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
    const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide1.xml") : null;
    const xml = read?.ok === true ? read.xml.text : "";
    return [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map(
      (m) => /<a:t>([^<]*)<\/a:t>/u.exec(m[0])?.[1] ?? /name="([^"]*)"/u.exec(m[0])?.[1] ?? "",
    );
  }

  it("writes a copy after the whole of an alternate content its line follows, not inside one of its branches", async () => {
    const wrap = (xml: string): string =>
      xml.replace(
        /<p:sp>(?:(?!<p:sp>).)*?name="Panel 3".*?<\/p:sp>/su,
        (panel) =>
          `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" Requires="a14">${panel}</mc:Choice><mc:Fallback>${panel}</mc:Fallback></mc:AlternateContent>`,
      );
    const bytes = partsRewritten(
      deck(),
      (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
      wrap,
    );
    const file = written("Pugmill order.pptx", bytes);
    expect((await ao("open", file)).exit).toBe(0);
    const line = "rounded rectangle · x 6.00 y 3.00 w 2.00 h 0.80 · text 12 pt: pug the marl";
    edit(file, 1, /^\{[a-z0-9]+\} rectangle · /u, (panel) => `${panel}\n${line}`);
    const out = (await ao("save", file)).text;
    expect(out).not.toContain("Not written");
    // The panel is there once a branch, and the copy once, after both.
    expect(drawn(file)).toEqual([
      "Pugmill order",
      "sieve the marl",
      "Panel 3",
      "Panel 3",
      "pug the marl",
      "two passes a batch",
    ]);
  });
});
