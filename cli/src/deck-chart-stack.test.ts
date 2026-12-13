// A deck chart's `stacked` or `100% stacked` line draws its bars one on another, so each category's stack shows their
// total, as PowerPoint's Stacked and 100% Stacked Column do: c:grouping stacked or percentStacked, and c:overlap 100
// (ECMA-376 Part 1). The line shows how the file stacks a chart, a line written under a chart restacks it, and a new
// chart's line makes it stacked.
import { readFileSync, writeFileSync } from "node:fs";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck } from "@agentic-office/service/core/pml";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** One slide with a column chart of mugs and bowls fired in two kilns, on the Office theme. */
const kilns = (): Uint8Array =>
  writePptx({
    title: "Kilns",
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
            body: { paras: [{ runs: [{ text: "Firings" }] }] },
          },
          { kind: "chart", name: "Chart 2", box: box(0.5, 1.8, 6, 5), chart: 0 },
        ],
      },
    ],
    charts: [
      {
        title: "Pots fired by kiln",
        categories: ["North kiln", "South kiln"],
        series: [
          { name: "Mugs", values: [120, 95] },
          { name: "Bowls", values: [60, 80] },
        ],
      },
    ],
    media: [],
  });

/** Each chart part's text, by its title. */
function charts(file: string): Map<string, string> {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const deck = opened.ok ? readDeck(opened.doc) : null;
  if (!opened.ok || deck?.ok !== true) throw new Error("the deck does not read");
  const out = new Map<string, string>();
  for (const k of deck.model.kept) {
    const x = k.kind === "chart" ? partXml(opened.doc, k.part) : undefined;
    if (x?.ok !== true) continue;
    const title = /<a:t>([^<]*)<\/a:t>/u.exec(x.xml.text)?.[1] ?? "";
    out.set(title, x.xml.text);
  }
  return out;
}

const stackOf = (xml: string | undefined): string =>
  `${/<c:grouping val="(\w+)"\/>/u.exec(xml ?? "")?.[1] ?? "none"} · overlap ${/<c:overlap val="(-?\d+)"\/>/u.exec(xml ?? "")?.[1] ?? "none"}`;

/** Slide 1's chart lines with `line` in place of a stacking line, or after its last series line. */
function stackLine(file: string, line: string): void {
  const lines = readFileSync(slidePath(file, 1), "utf8").split("\n");
  const at = lines.findIndex((l) => /^ {2}(?:100% )?stacked$/u.test(l));
  if (at >= 0) lines[at] = line;
  else lines.splice(lines.findLastIndex((l) => /^ {2}series "/u.test(l)) + 1, 0, line);
  writeFileSync(slidePath(file, 1), lines.join("\n"));
}

it("restacks a chart by its line, shows the line, and makes a new chart stacked", async () => {
  const file = written("Kilns.pptx", kilns());
  await ao("open", file);
  stackLine(file, "  stacked");
  const first = await ao("save", file);
  const stacked = stackOf(charts(file).get("Pots fired by kiln"));
  const shown = /^ {2}stacked$/mu.test(readFileSync(slidePath(file, 1), "utf8"));
  stackLine(file, "  100% stacked");
  await ao("save", file);
  const percent = stackOf(charts(file).get("Pots fired by kiln"));
  pieceAdded(
    file,
    1,
    'chart column · x 7.00 y 1.80 w 5.50 h 5.00\n  title: Glazes fired by kiln\n  categories: North kiln · South kiln\n  series "Gloss": 40 · 25\n  series "Matte": 15 · 30\n  stacked',
  );
  const made = await ao("save", file);
  expect({
    receipt: first.text.includes("series stacked"),
    stacked,
    shown,
    percent,
    made: stackOf(charts(file).get("Glazes fired by kiln")),
    refused: /not written/u.test(made.text),
  }).toEqual({
    receipt: true,
    stacked: "stacked · overlap 100",
    shown: true,
    percent: "percentStacked · overlap 100",
    made: "stacked · overlap 100",
    refused: false,
  });
});
