// Words drawn on one lane of a lane diagram that run past its foot onto the next lane are told so with what keeps them
// on their lane, and never told that a taller lane does: a taller lane would run onto the next.
import { box, writePptx, type GPiece } from "@agentic-office/bench/generator/pptx";
import { readFileSync } from "node:fs";
import { afterEach, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const lane = (name: string, y: number, rgb: string): GPiece => ({
  kind: "shape",
  name,
  geom: "rect",
  box: box(0.6, y, 12.1, 1.4),
  fill: { rgb },
});

/** Two lanes, one under the other, and a text box on the first whose words run onto the second. */
const deck = (): Uint8Array =>
  writePptx({
    title: "Slip lanes",
    theme: {
      name: "Office",
      colors: {
        dk1: "000000",
        lt1: "FFFFFF",
        dk2: "44546A",
        lt2: "E7E6E6",
        accent1: "1F5C8A",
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
            body: { paras: [{ runs: [{ text: "Slip lanes" }] }] },
          },
          lane("upper", 1.6, "DCE6F0"),
          lane("lower", 3.0, "F4E3C1"),
          {
            kind: "shape",
            name: "settle",
            textBox: true,
            box: box(6, 2.4, 2.6, 1.2),
            body: { paras: [{ runs: [{ text: "settle the slip overnight in the tank", size: 18 }] }] },
          },
        ],
      },
    ],
    charts: [],
    media: [],
  });

it("names no taller lane for words that run past their lane's foot onto the next lane", async () => {
  const file = written("slip lanes.pptx", deck());
  expect((await ao("open", file)).exit).toBe(0);
  const slide = readFileSync(slidePath(file, 1), "utf8");
  const next = /^\{([a-z0-9]+)\} rectangle · x 0\.60 y 3\.00 /mu.exec(slide)?.[1];
  const line = slide.split("\n").find((l) => / text box · .*settle the slip/u.test(l)) ?? "";
  expect({
    pastFoot: /words run \d\.\d\d in past the foot of the band they are drawn on/u.test(line),
    keeps: /fewer words or a smaller size keeps them on it/u.test(line),
    taller: /\bin taller, /u.test(line),
    onto: line.includes(`would run onto {${next ?? ""}}`),
  }).toEqual({ pastFoot: true, keeps: true, taller: false, onto: true });
});
