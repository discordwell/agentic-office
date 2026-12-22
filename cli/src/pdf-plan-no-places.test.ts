// A drawing's labelled boxes, as the buildings of a plan, are no places for answers: fields.md lists none of them, with
// the plan's own title block beside them or not. A form's boxes are, beside or under their labels, in a row or a column
// of their like, or alone after a colon.
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { letterPage } from "./testing/pdf-written.ts";

afterEach(removeCopies);

const said = (x: number, y: number, words: string, size = 8): string =>
  `0 g BT /F1 ${size} Tf ${x} ${y} Td (${words}) Tj ET`;
const box = (x: number, y: number, w: number, h: number): string => `0 0 0 RG 0.8 w ${x} ${y} ${w} ${h} re S`;

async function places(...draw: string[]): Promise<string[]> {
  const file = written("Moorings.pdf", letterPage(draw));
  expect((await runAo(["open", file], {})).exit).toBe(0);
  const lines = readFileSync(join(`${file}.ao`, "fields.md"), "utf8").split("\n");
  return lines.filter((l) => l.startsWith("{")).map((l) => l.replace(/^\{[^}]*\}\s*/u, "").trim());
}

const PLAN = [
  box(40, 60, 530, 680),
  said(60, 715, "Block plan 1:500", 12),
  said(110, 610, "Chandlery, existing"),
  box(80, 540, 150, 60),
  said(330, 610, "Net store"),
  box(300, 540, 110, 60),
  said(360, 460, "Proposed slipway shed, 6.2 m"),
  box(330, 390, 160, 60),
  said(100, 340, "Winch"),
  box(80, 270, 50, 60),
];

describe("a plan's labelled buildings", () => {
  it("are no places for answers", async () => {
    expect(await places(...PLAN)).toEqual([]);
  });

  it("are none beside a title block with a blank of its own", async () => {
    const block = [box(400, 80, 60, 20), box(460, 80, 90, 20), said(404, 86, "Checked")];
    expect(await places(...PLAN, ...block)).toEqual(["Checked [printed box]:"]);
  });
});

describe("a form's boxes", () => {
  it.each([
    ["under labels that start where they start", [said(72, 640, "First name"), box(72, 610, 200, 24), said(300, 640, "Remarks"), box(300, 560, 240, 74)], ["First name", "Remarks"]],
    ["beside their labels", [said(72, 632, "Berth"), box(120, 620, 200, 30)], ["Berth"]],
    ["beside their labels at the top of a high box", [said(72, 640, "Damage"), box(120, 560, 60, 90)], ["Damage"]],
    ["in a column of their like, far from their labels", [said(72, 646, "Berth"), box(330, 640, 200, 18), said(72, 606, "Length"), box(330, 600, 200, 18)], ["Berth", "Length"]],
    ["alone and high, after a colon", [said(110, 640, "Sketch of the berth:"), box(72, 330, 200, 300)], ["Sketch of the berth:"]],
  ])("are places %s", async (_, draw, labels) => {
    expect(await places(...draw)).toEqual(labels.map((l) => `${l} [printed box]:`));
  });
});
