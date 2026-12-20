// A new text box line with its own box among a group's members, under a text box member, is a copy of that member at
// that box holding the line's words, as a new rectangle line under a rectangle is: a group has no words of its own,
// so the line is not refused as words of the group.
import { readFileSync } from "node:fs";
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, edit, reread } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const label = (name: string, y: number, text: string): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(0.9, y, 0.7, 0.36),
  body: { paras: [{ runs: [{ text, size: 12 }] }] },
});

const rule = (name: string, y: number): GPiece => ({
  kind: "shape",
  name,
  geom: "rect",
  box: box(1.7, y, 9, 0.02),
  fill: { rgb: "BBBBBB" },
});

/** One slide: a group of two rules and their two scale labels, "0" at the foot and "40" above it. */
const scale = (): Uint8Array =>
  writePptx({
    title: "Skerrow tally",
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
            body: { paras: [{ runs: [{ text: "Skerrow tally" }] }] },
          },
          {
            kind: "group",
            name: "Scale",
            box: box(0.9, 2.5, 9.8, 2.36),
            children: [
              rule("Rule 0", 4.68),
              rule("Rule 40", 3.68),
              label("Label 0", 4.5, "0"),
              label("Label 40", 3.5, "40"),
            ],
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

/** The words of the saved slide's group, in the file. */
const inGroup = (file: string): string[] => {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const read = opened.ok ? partXml(opened.doc, "/ppt/slides/slide1.xml") : null;
  const xml = read?.ok === true ? read.xml.text : "";
  const group = /<p:grpSp>[\s\S]*<\/p:grpSp>/u.exec(xml)?.[0] ?? "";
  return [...group.matchAll(/<a:t>([^<]*)<\/a:t>/gu)].map((m) => m[1] ?? "");
};

it("writes a new text box line under a group's text box member as a copy of it at that box", async () => {
  const file = written("Skerrow.pptx", scale());
  await ao("open", file);
  edit(file, 1, /text box · x 0\.90 y 3\.50 .*: 40$/u, (l) =>
    `${l}\n  text box · x 0.90 y 2.50 w 0.70 h 0.36: 80`,
  );
  const saved = await ao("save", file);
  const now = await reread(file, 1);
  expect({
    exit: saved.exit,
    refused: saved.text.includes("not written"),
    copy: /takes a copy of \{[a-z0-9]+\} at x 0\.90 y 2\.50 w 0\.70 h 0\.36: "80"/u.test(saved.text),
    line: /^ {2}\{[a-z0-9]+\} text box · x 0\.90 y 2\.50 w 0\.70 h 0\.36\b.*: 80$/mu.test(now),
    words: inGroup(file).sort(),
  }).toEqual({ exit: 0, refused: false, copy: true, line: true, words: ["0", "40", "80"] });
});
