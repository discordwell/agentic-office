// What a fill draws in a box: the value whole, where and as large as the form has it, and as large as a viewer that
// lays it out itself (as PDFKit does, from the value and its size) shows it whole too.
import { expect, test } from "vitest";
import { formOf, opened, type Box } from "../testing/form.ts";
import { buildPdf, formObjects } from "../objects/testing/build.ts";
import { pathObject } from "../read/testing/engine.ts";
import { drawnRuns, type DrawnRun } from "./decode.ts";
import { drawFont } from "./fonts.ts";

const box = (height: number, keys: string, width = 200): Box => ({ name: "Notes", at: [72, 300, 72 + width, 300 + height], keys: `/FT /Tx ${keys}` });
const MULTILINE = "/Ff 4096";

async function drawn(b: Box, value: string, page: Parameters<typeof formOf>[0] = { boxes: [] }) {
  const form = await formOf({ ...page, boxes: [b] });
  const out = form.filled({ [b.name]: value });
  const runs = out.built.changes.flatMap((c): DrawnRun[] => (c.value.t === "stream" ? drawnRuns(c.value.v.raw, (name) => drawFont(form.doc, name)) : []));
  return { runs, facts: out.facts, text: runs.map((r) => r.text) };
}

test("a line stands where its field sets it, a row of cells has a letter a cell, and a long value goes on inside its box", async () => {
  const right = await drawn(box(20, "/Q 2 /DA (/Helv 10 Tf 0 g)"), "Rook");
  expect(right.text).toEqual(["Rook"]);
  // "Rook" is 23.34 pt wide at 10 pt in Helvetica, and ends 2 pt from the box's side.
  expect(right.runs[0]?.x).toBeCloseTo(200 - 2 - 23.34, 1);
  const cells = await drawn(box(20, "/MaxLen 5 /Ff 16777216 /DA (/Helv 10 Tf 0 g)", 100), "97301");
  expect(cells.text).toEqual(["9", "7", "3", "0", "1"]);
  expect(cells.runs.map((r) => Math.floor(r.x / 20))).toEqual([0, 1, 2, 3, 4]);
  const long = "418 Alder Way, Tolvey, Nevada 97301, United States";
  const wrapped = await drawn(box(60, `${MULTILINE} /DA (/Helv 10 Tf 0 g)`, 120), long);
  expect(wrapped.text.length).toBeGreaterThan(1);
  expect(wrapped.text.join(" ").replace(/ +/gu, " ")).toBe(long);
});

// The least height of a box at which PDFKit shows two lines at a whole size: 26 pt at 8, 30 at 10, 34 at 12.
test("several lines are set smaller only where a viewer that lays them out itself would cut one, and as little as that takes", async () => {
  const sized = async (height: number, size: number, value = "Line one\nLine two"): Promise<unknown> => {
    const { facts } = await drawn(box(height, `${MULTILINE} /DA (/Helv ${size} Tf 0 g)`), value);
    return [facts.resized.map((r) => r.to), facts.cut.length];
  };
  expect(await sized(30, 10)).toEqual([[], 0]);
  expect(await sized(29.5, 10)).toEqual([[9.4], 0]);
  expect(await sized(34, 12)).toEqual([[], 0]);
  expect(await sized(30, 0)).toEqual([[10.4], 0]);
  // Five lines go into no size from 4 pt up there, and the answer says so.
  expect((await sized(26.5, 0, "a\nb\nc\nd\ne")) as unknown[]).toEqual([[], 1]);
});

test("a box whose value a viewer may draw over a printed rule is named, and one whose rules lie clear of the lines is not", async () => {
  const over = async (rules: readonly number[], value = "12 Elm Street\nSpringfield, OR 97000"): Promise<number> => {
    const objects = rules.map((top, i) => pathObject(i, { x0: 60, top, x1: 420, bottom: top + 0.5 }, "#000000"));
    return (await drawn(box(45, `${MULTILINE} /DA (/Helv 9 Tf 0 g)`, 328), value, { boxes: [], objects })).facts.overRules.length;
  };
  expect(await over([320, 330])).toBe(1);
  expect(await over([340])).toBe(0);
});

test("a value starts under the words that are printed in its box, and the box is named", async () => {
  const question = { text: "2. If employed, my employer's name and address are:", x: 72, baseline: 304 };
  const { runs, facts } = await drawn(box(44, `${MULTILINE} /DA (/Helv 9 Tf 0 g)`, 328), "Bakery", { boxes: [], runs: [question] });
  // From the box's bottom, 344 pt down the page; its capitals reach 0.718 of 9 pt over its line.
  expect(344 - ((runs[0]?.y ?? 0) + 0.718 * 9)).toBeGreaterThanOrEqual(question.baseline);
  expect(facts.underPrint).toHaveLength(1);
});

test("a form's own typeface gives the widths of its letters and names the ones it lacks", async () => {
  const font = drawFont(await opened(buildPdf(formObjects("Ada"), "/Root 1 0 R")), "Helv");
  expect([font?.encode("Ada").missing, font?.encode("Nguy\u1ec5n").missing, font?.width(65)]).toEqual([[], ["\u1ec5"], 667]);
  const two = formObjects("Ada").map((o) => ({ ...o, body: o.body.replace(/\/Helv \d+ 0 R/u, "/Helv 20 0 R") }));
  const wide = [
    { num: 20, body: "<< /Type /Font /Subtype /Type0 /BaseFont /Punt /Encoding /Identity-H /DescendantFonts [21 0 R] >>" },
    { num: 21, body: "<< /Type /Font /Subtype /CIDFontType2 /BaseFont /Punt /DW 500 /W [3 5 640 9007199254740992 9007199254740992 700] >>" },
  ];
  const punt = drawFont(await opened(buildPdf([...two, ...wide], "/Root 1 0 R")), "Helv");
  expect([4, 6].map((code) => punt?.width(code))).toEqual([640, 500]);
});
