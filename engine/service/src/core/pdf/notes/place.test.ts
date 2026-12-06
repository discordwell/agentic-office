// Where a note's mark goes: level with the first line of what it is about, by that line's own band, so an icon never
// sits a line off or between two lines, where an icon for a list's second name reads as about the first; and
// clear of filled shapes as well as text, so a printed note never covers a shaded bar or a black box.
import { describe, expect, test } from "vitest";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody } from "../objects/testing/build.ts";
import { readPdf, type PdfModel } from "../read/index.ts";
import { fakeEngineDoc, pathObject, type FakePage } from "../read/testing/engine.ts";
import { countingAnchors, noForm } from "../read/testing/index.ts";
import { placeMark } from "./place.ts";

async function onePage(drawn: FakePage): Promise<PdfModel> {
  const opened = await openObjects(
    buildPdf(
      [
        { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
        { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 >>" },
        { num: 3, body: "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents 4 0 R >>" },
        { num: 4, body: streamBody("", "") },
      ],
      "/Root 1 0 R",
    ),
  );
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  return readPdf(
    { doc: opened.doc, engine: fakeEngineDoc([drawn]) },
    { anchors: countingAnchors(), form: noForm },
  );
}

describe("a note's icon about one of two near lines", () => {
  test("stays level with that line's own band, never drifting a line off, though the margin there is taken", async () => {
    const model = await onePage({
      runs: [
        { text: "First name on the list", x: 72, baseline: 100 },
        { text: "Second name on the list", x: 72, baseline: 112 },
      ],
    });
    const p = model.pages[0];
    const second = p?.lines[1]?.rect;
    if (p === undefined || second === undefined) throw new Error("no second line");
    // Marks this update already placed, level with the second line in both margins beside the text.
    const taken = [
      { x0: 40, top: 100, x1: 70, bottom: 112 },
      { x0: 189, top: 100, x1: 215, bottom: 112 },
    ];
    const placed = placeMark(model, p, second, { w: 24, h: 24 }, taken);
    const middle = (placed.box.top + placed.box.bottom) / 2;
    expect(middle).toBeGreaterThanOrEqual(second.top);
    expect(middle).toBeLessThanOrEqual(second.bottom);
  });
});

describe("a note's mark beside a shaded bar", () => {
  test("goes clear of the bar, not on it", async () => {
    const bar = { x0: 250, top: 80, x1: 600, bottom: 112 };
    const model = await onePage({
      runs: [{ text: "Section 2. Income and assets", x: 72, baseline: 100 }],
      objects: [pathObject(0, bar, "#d0d0d0")],
    });
    const p = model.pages[0];
    const target = p?.lines[0]?.rect;
    if (p === undefined || target === undefined) throw new Error("no line");
    const b = placeMark(model, p, target, { w: 100, h: 30 }, []).box;
    const meets = b.x0 < bar.x1 && bar.x0 < b.x1 && b.top < bar.bottom && bar.top < b.bottom;
    expect(meets).toBe(false);
  });
});
