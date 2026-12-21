// A body that overflows is told a text size at which its words, as they stand, fit: never one larger than the size
// that overflows, so the advice does not go round between two sizes. `text N pt` sizes each paragraph's end mark too,
// one the paragraph did not state included, so the body's empty lines and the line typed after its last word take
// the size.
import { readFileSync, writeFileSync } from "node:fs";
import { writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const LINES = [
  "Shelves wiped",
  "Cones set",
  "Vent half open",
  "Readings logged",
  "Cooling day",
  "Pinholes sorted",
  "Shelves listed",
  "Log signed",
  "Alarm checked",
  "Kiln swept",
  "Bricks counted",
  "Door sealed",
];

const placeholder = (name: string, type: "title" | "body", idx: number, paras: string[]): GPiece => ({
  kind: "shape",
  name,
  ph: { type, idx },
  body: { paras: paras.map((text) => ({ runs: [{ text }] })) },
});

/** A slide of twelve short bullets at the body's 24 pt, too many for its box, their paragraphs stating no end. */
const deck = (): Uint8Array =>
  partsRewritten(
    writePptx({
      title: "Kiln days",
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
          layout: "Title and Content",
          pieces: [
            placeholder("Title 1", "title", 0, ["Kiln days"]),
            placeholder("Body 2", "body", 1, LINES),
          ],
        },
      ],
      charts: [],
      media: [],
    }),
    (d) => [d.slides[0]?.part].filter((p) => p !== undefined),
    (xml) =>
      xml.replace(/<p:sp>(?:(?!<p:sp>).)*?Shelves wiped.*?<\/p:sp>/su, (sp) =>
        sp.replace(/<a:endParaRPr[^>]*\/>/gu, ""),
      ),
  );

/** The content line of slide 1 with its size set to `pt`. */
function sized(file: string, pt: number): void {
  const path = slidePath(file, 1);
  const text = readFileSync(path, "utf8").replace(
    /^(\{[a-z0-9]+\} content · x \S+ y \S+ w \S+ h \S+)(.*)$/mu,
    (_, head: string, facts: string) =>
      `${head}${facts.replace(/ · text \d+ pt(?: · \d+ pt under [^·]*)?/u, "")} · text ${pt} pt`,
  );
  writeFileSync(path, text);
}

/** The size each paragraph of the saved body states for its end, in hundredths of a point. */
function endSizes(file: string): string[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide1.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  const sp = [...xml.matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0]).find((s) => s.includes("Shelves wiped")) ?? "";
  return [...sp.matchAll(/<a:p>.*?<\/a:p>/gsu)].map((p) => /<a:endParaRPr[^>]* sz="(\d+)"/u.exec(p[0])?.[1] ?? "none");
}

it("names a size the overflowing words fit at, smaller than the one written, and that size fits", async () => {
  const file = written("Kiln days.pptx", deck());
  expect((await ao("open", file)).exit).toBe(0);
  sized(file, 18);
  const first = (await ao("save", file)).text;
  const named = /overflows by [\d.]+ in \(needs [\d.]+ in\): write `text (\d+) pt` for `text 18 pt`/u.exec(first);
  expect(named?.[0] ?? first).toMatch(/write `text \d+ pt` for `text 18 pt`/u);
  const pt = Number(named?.[1]);
  expect(pt).toBeLessThan(18);
  sized(file, pt);
  const second = (await ao("save", file)).text;
  expect(second).not.toMatch(/overflows by/u);
  expect(endSizes(file)).toEqual(LINES.map(() => String(pt * 100)));
});
