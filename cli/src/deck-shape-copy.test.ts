// A new line naming a shape the slide already shows (`rounded rectangle · x … y … w … h …: words`) is a copy of the
// nearest such shape above it: the saved slide holds the same preset shape, fill and outline at the line's box, with the
// line's words in that shape's text look, one paragraph or as many as it holds. A connector's new line is still refused,
// as a copy would keep the ends it is glued to.
import { readFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const title = (text: string) =>
  ({
    kind: "shape",
    name: "Title 1",
    ph: { type: "title", idx: 0 },
    body: { paras: [{ runs: [{ text }] }] },
  }) as const;

/** Slide 1: a step box and a box joined to it; slide 2: a box of a name over a role. */
const pugmill = (): Uint8Array =>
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
          title("Pugmill order"),
          {
            kind: "shape",
            name: "Sieve 2",
            geom: "roundRect",
            box: box(1, 2.3, 1.6, 0.8),
            fill: { rgb: "D9E8F5" },
            line: { rgb: "1F4E79" },
            body: { paras: [{ runs: [{ text: "sieve the marl", size: 12 }] }] },
          },
        ],
      },
      {
        layout: "Title Only",
        pieces: [
          title("Wareboard"),
          {
            kind: "shape",
            name: "Sorter 3",
            geom: "roundRect",
            box: box(1, 2.3, 3, 0.9),
            fill: { rgb: "F2E6D9" },
            line: { rgb: "7A4B1F" },
            body: {
              paras: [
                { runs: [{ text: "Odalys Brenk", size: 14 }] },
                { runs: [{ text: "Wareboard banding", size: 11 }] },
              ],
            },
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

async function opened(): Promise<string> {
  const file = written("Pugmill order.pptx", pugmill());
  if ((await ao("open", file)).exit !== 0) throw new Error("the deck does not open");
  return file;
}

/** The saved slide's shape that holds `words`: its preset, fill, outline and each paragraph's words and size. */
function shapeOf(file: string, n: number, words: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, `/ppt/slides/slide${n}.xml`) : null;
  const xml = read?.ok === true ? read.xml.text : "";
  const sp = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]).find((s) => s.includes(words)) ?? "";
  const prst = /prst="(\w+)"/u.exec(sp)?.[1] ?? "none";
  const spPr = /<p:spPr>.*?<\/p:spPr>/su.exec(sp)?.[0] ?? "";
  const fill = /<a:solidFill><a:srgbClr val="(\w+)"/u.exec(spPr.replace(/<a:ln\b.*?<\/a:ln>/su, ""))?.[1];
  const ln = /<a:ln\b.*?<a:srgbClr val="(\w+)"/su.exec(spPr)?.[1];
  const paras = [...sp.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) => {
    const text = [...p[0].matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((t) => t[1] ?? "").join("");
    return `${text} ${/sz="(\d+)"/u.exec(p[0])?.[1] ?? "?"}`;
  });
  return `${prst} fill ${fill ?? "none"} outline ${ln ?? "none"}: ${paras.join(" / ")}`;
}

it("copies the rounded rectangle above a new line of one, in its shape, fill, outline and text look", async () => {
  const file = await opened();
  const line = "rounded rectangle · x 4.00 y 2.30 w 1.60 h 0.80 · text 12 pt: pug the marl";
  pieceAdded(file, 1, line);
  const out = (await ao("save", file)).text;
  const from = /^\{([a-z0-9]+)\} rounded rectangle /mu.exec(readFileSync(slidePath(file, 1), "utf8"))?.[1];
  expect(out).toContain(`a rounded rectangle added, a copy of {${from}} at x 4.00 y 2.30 w 1.60 h 0.80: "pug the marl"`);
  expect(out).not.toContain("Not written");
  expect(shapeOf(file, 1, "pug the marl")).toBe("roundRect fill D9E8F5 outline 1F4E79: pug the marl 1200");
  expect(shapeOf(file, 1, "sieve the marl")).toBe("roundRect fill D9E8F5 outline 1F4E79: sieve the marl 1200");
  expect(await reread(file, 1)).toMatch(
    /^\{[a-z0-9]+\} rounded rectangle · x 4\.00 y 2\.30 w 1\.60 h 0\.80 · .*: pug the marl$/mu,
  );
});

it("copies a box of two paragraphs with each new paragraph in the look of its own", async () => {
  const file = await opened();
  pieceAdded(file, 2, "rounded rectangle · x 5.00 y 2.30 w 3.00 h 0.90\n  Mabyn Tarr\n  Bisque sorter");
  const out = (await ao("save", file)).text;
  expect(out).not.toContain("Not written");
  expect(shapeOf(file, 2, "Mabyn Tarr")).toBe(
    "roundRect fill F2E6D9 outline 7A4B1F: Mabyn Tarr 1400 / Bisque sorter 1100",
  );
  expect(shapeOf(file, 2, "Odalys Brenk")).toBe(
    "roundRect fill F2E6D9 outline 7A4B1F: Odalys Brenk 1400 / Wareboard banding 1100",
  );
  // Three paragraphs under a copy of a box of two is named with what to write, and nothing is added.
  pieceAdded(file, 2, "rounded rectangle · x 5.00 y 4.30 w 3.00 h 0.90\n  Mabyn Tarr\n  Bisque sorter\n  nights");
  const three = (await ao("save", file)).text;
  expect(three).toMatch(
    /not written: a new rounded rectangle is a copy of \{[a-z0-9]+\}, the rounded rectangle above it: write its words on its line after `: `, or 2 paragraphs under it/u,
  );
});

it("still refuses a new connector line on a slide that shows a box", async () => {
  const file = await opened();
  pieceAdded(file, 1, "connector · x 2.60 y 2.70 w 1.40 h 0.00");
  const out = (await ao("save", file)).text;
  expect(out).toContain("a save adds no connector by a new line");
  expect(out).not.toContain("a copy of");
});
