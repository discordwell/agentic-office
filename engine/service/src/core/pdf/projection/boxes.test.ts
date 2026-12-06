// What a page's black boxes are read as. "Over no text" tells a reader that nothing is under a box over a photograph,
// and a box drawn as thin strips is still a box.
import { FB_VIEW } from "@agentic-office/contracts/pdf-view";
import { describe, expect, test } from "vitest";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody } from "../objects/testing/build.ts";
import { readPdf, type PdfModel } from "../read/index.ts";
import { fakeEngineDoc, imageObject, pathObject, type FakePage } from "../read/testing/engine.ts";
import { countingAnchors, noForm } from "../read/testing/index.ts";
import { pageView } from "./pages.ts";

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

const boxesOf = (m: PdfModel): string[] => pageView(m, 0, FB_VIEW, true).boxes.map((b) => b.words);

describe("a black box drawn as thin strips", () => {
  test("is one box when the strips meet edge to edge, and no box when they leave gaps, as a barcode's bars do", async () => {
    const strip = (k: number, x: number, w: number): ReturnType<typeof pathObject> =>
      pathObject(k, { x0: x, top: 200, x1: x + w, bottom: 214 }, "#000000");
    const drawn = await onePage({
      runs: [{ text: "Mailing label", x: 72, baseline: 210 }],
      objects: [
        ...Array.from({ length: 40 }, (_, k) => strip(k, 160 + 2.4 * k, 2.4)),
        ...Array.from({ length: 30 }, (_, k) => strip(40 + k, 160 + 2.4 * k, 1.2)).map((o) => ({
          ...o,
          rect: { ...o.rect, top: 400, bottom: 430 },
        })),
      ],
    });
    const boxes = drawn.pages[0]?.darkBoxes ?? [];
    const at = boxes.map((b) => [b.rect.x0, b.rect.x1, b.rect.top].map(Math.round));
    expect(at).toEqual([[160, 256, 200]]);
  });
});

describe("a black box over a photograph", () => {
  test("says the picture under it stays in the file, not that it is over nothing", async () => {
    const drawn = await onePage({
      runs: [{ text: "Figure 3. The north gate", x: 100, baseline: 540 }],
      objects: [
        imageObject(0, { x0: 100, top: 300, x1: 400, bottom: 520 }),
        pathObject(1, { x0: 180, top: 420, x1: 300, bottom: 450 }, "#000000"),
      ],
    });
    const [words] = boxesOf(drawn);
    expect(words).toContain("over an image, whose pixels under the box stay in the file");
    expect(words).not.toContain("over no text");
  });
});
