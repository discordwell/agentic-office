// A new line naming a kind of shape whose nearest piece above it holds no words, a lane's filled rectangle with no
// text body, copies it holding the line's words, centred in it; two paragraphs under such a line are named with the
// one-paragraph form, kept as written, and that form then saves.
import { readFileSync, writeFileSync } from "node:fs";
import { box, writePptx } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { afterEach, expect, it } from "vitest";
import { ao, pieceAdded, reread, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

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

it("names the one-paragraph form for two paragraphs under it, keeps them, and saves that form", async () => {
  const file = await opened();
  pieceAdded(file, 1, "rectangle · x 0.80 y 3.50 w 11.50 h 1.20\n  Slip lane\n  Dip tank");
  const out = (await ao("save", file)).text;
  expect(out).toContain("write its words on its line after `: `, one paragraph");
  expect(readFileSync(slidePath(file, 1), "utf8")).toContain("h 1.20\n  Slip lane\n  Dip tank\n");
  const path = slidePath(file, 1);
  const two = "h 1.20\n  Slip lane\n  Dip tank\n";
  writeFileSync(path, readFileSync(path, "utf8").replace(two, "h 1.20: Slip lane↵Dip tank\n"));
  const again = (await ao("save", file)).text;
  expect(again).not.toContain("Not written");
  expect(shapeOf(file, "Slip lane")).toBe("rect fill DCE6F0: Slip laneDip tank");
});
