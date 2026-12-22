// A bar or column chart whose value axis starts above zero draws bars whose lengths overstate their differences: its
// slide's file flags it, and the chart's `value axis:` line, its start and end, each a number or auto, sets where the
// axis starts. A chart that sets either end shows them on that line.
import { readFileSync, writeFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** One slide with a column chart of two bars close in value, 4,446 and 4,612, on the Office theme. */
const crates = (): Uint8Array =>
  writePptx({
    title: "Crates",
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
            body: { paras: [{ runs: [{ text: "Crates packed" }] }] },
          },
          { kind: "chart", name: "Chart 2", box: box(1, 1.8, 8, 5), chart: 0 },
        ],
      },
    ],
    charts: [
      {
        title: "Crates packed by season",
        categories: ["Spring", "Autumn"],
        series: [{ name: "Crates", values: [4446, 4612] }],
      },
    ],
    media: [],
  });

/** The deck's chart with its value axis set to start at 4,000. */
const startSet = (bytes: Uint8Array): Uint8Array =>
  partsRewritten(
    bytes,
    (d) => d.kept.flatMap((k) => (k.kind === "chart" ? [k.part] : [])),
    (xml) =>
      xml.replace(/(<c:valAx>[\s\S]*?<c:orientation val="minMax"\/>)/u, '$1<c:min val="4000"/>'),
  );

/** The chart part's value axis's c:scaling. */
function scalingOf(file: string): string {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  const part = deck?.ok === true ? deck.model.kept.find((k) => k.kind === "chart")?.part : null;
  const x = !opened.ok || part == null ? undefined : partXml(opened.doc, part);
  if (x?.ok !== true) throw new Error("the chart does not read");
  return /<c:valAx>[\s\S]*?(<c:scaling>[\s\S]*?<\/c:scaling>)/u.exec(x.xml.text)?.[1] ?? "";
}

const slide = (file: string): string => readFileSync(slidePath(file, 1), "utf8");
const flagged = (text: string): string | undefined =>
  text.split("\n").find((l) => /⚑ the chart's scale starts/u.test(l));

/** Slide 1's chart lines with `value axis: 0 to auto` in place of its value axis line, or added after its series. */
function startsAtZero(file: string): void {
  const lines = slide(file).split("\n");
  const at = lines.findIndex((l) => /^ {2}value axis: /u.test(l));
  if (at >= 0) lines[at] = "  value axis: 0 to auto";
  else
    lines.splice(
      lines.findIndex((l) => /^ {2}series "/u.test(l)) + 1,
      0,
      "  value axis: 0 to auto",
    );
  writeFileSync(slidePath(file, 1), lines.join("\n"));
}

describe("a column chart whose value axis starts above zero", () => {
  it("is flagged where its bars are close in value, and the line the flag gives starts it at zero", async () => {
    const file = written("Deck.pptx", crates());
    await ao("open", file);
    const flag = flagged(slide(file));
    startsAtZero(file);
    const save = await ao("save", file);
    expect({
      flag: flag?.includes("above zero") === true && flag.includes("`value axis: 0 to auto`"),
      min: scalingOf(file).includes('<c:min val="0"/>'),
      line: /^ {2}value axis: 0 to auto$/mu.test(slide(file)),
      after: flagged(slide(file)),
      receipt: save.text.includes("value axis set: 0 to auto"),
    }).toEqual({ flag: true, min: true, line: true, after: undefined, receipt: true });
  });

  it("shows a start the file sets on its line and in the flag, and the line changed moves it", async () => {
    const file = written("Deck.pptx", startSet(crates()));
    await ao("open", file);
    const before = slide(file);
    startsAtZero(file);
    await ao("save", file);
    expect({
      line: /^ {2}value axis: 4000 to auto$/mu.test(before),
      flag: flagged(before)?.includes("starts at 4000, not at zero") === true,
      scaling: scalingOf(file),
      after: flagged(slide(file)),
    }).toEqual({
      line: true,
      flag: true,
      scaling: '<c:scaling><c:orientation val="minMax"/><c:min val="0"/></c:scaling>',
      after: undefined,
    });
  });
});
