// A new line copying a shape is drawn where the line stands among the slide's lines, back to front: written after a
// panel that the copy sits on, the copy is drawn in front of the panel, not behind it next to the piece it copies. So
// it is with several pieces between, with several copies one after another, and after a piece that newer versions
// draw and older ones do not.
import { readFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, edit, pieceAdded } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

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

it("draws a copy written after a panel in front of the panel, behind the pieces whose lines follow", async () => {
  const file = written("Pugmill order.pptx", deck());
  expect((await ao("open", file)).exit).toBe(0);
  const line = "rounded rectangle · x 6.00 y 3.00 w 2.00 h 0.80 · text 12 pt: pug the marl";
  edit(file, 1, /^\{[a-z0-9]+\} rectangle · /u, (panel) => `${panel}\n${line}`);
  const out = (await ao("save", file)).text;
  expect(out).not.toContain("Not written");
  expect(out).not.toMatch(/in front of rounded rectangle/u);
  expect(drawn(file)).toEqual(["Pugmill order", "sieve the marl", "Panel 3", "pug the marl", "two passes a batch"]);
});

it("draws copies written after several pieces in front of them all, one in front of another as their lines stand", async () => {
  const file = written("Pugmill order.pptx", deck());
  expect((await ao("open", file)).exit).toBe(0);
  for (const [k, words] of ["pug the marl", "wedge the marl"].entries())
    pieceAdded(file, 1, `rounded rectangle · x ${6 + 2 * k}.00 y 3.00 w 2.00 h 0.80 · text 12 pt: ${words}`);
  const out = (await ao("save", file)).text;
  expect(out).not.toContain("Not written");
  expect(drawn(file)).toEqual([
    "Pugmill order",
    "sieve the marl",
    "Panel 3",
    "two passes a batch",
    "pug the marl",
    "wedge the marl",
  ]);
});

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
