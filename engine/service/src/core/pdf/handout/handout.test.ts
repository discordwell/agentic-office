// A handout of slide pages given as a PDF: N slides a sheet in order, each its own drawing set as a form at its
// slide's shape inside the margins, its number beside it, and ruled lines beside or under it, never through it.
import { describe, expect, it } from "vitest";
import type { SlidesPerPage } from "@agentic-office/types";
import { dictOf, openObjects, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { pageTree, resolve } from "../read/index.ts";
import { handoutLayout, LINE_SPACING, MARGIN, PAPER, writeHandout } from "./index.ts";

const WIDE: readonly [number, number] = [960, 540];

/** `n` slide pages of `size`, page k printing "card k". */
function slidesPdf(n: number, size: readonly [number, number]): Uint8Array {
  const objects: BuildObject[] = [
    { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
    {
      num: 2,
      body: `<< /Type /Pages /Kids [${Array.from({ length: n }, (_, k) => `${3 + k} 0 R`).join(" ")}] /Count ${n} >>`,
    },
    ...Array.from({ length: n }, (_, k) => ({
      num: 3 + k,
      body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${size.join(" ")}] /Contents ${3 + n + k} 0 R /Resources << /Font << /F1 ${3 + 2 * n} 0 R >> >> >>`,
    })),
    ...Array.from({ length: n }, (_, k) => ({
      num: 3 + n + k,
      body: streamBody("", `BT /F1 40 Tf 80 300 Td (card ${k + 1}) Tj ET`),
    })),
    { num: 3 + 2 * n, body: "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" },
  ];
  return buildPdf(objects, "/Root 1 0 R");
}

async function opened(bytes: Uint8Array): Promise<ObjectDoc> {
  const o = await openObjects(bytes);
  if (!o.ok) throw new Error(`does not open: ${o.refusal.reason}`);
  return o.doc;
}

const latin1 = new TextDecoder("latin1");
/** A stream's data as text; "" for none. */
const dataOf = (doc: ObjectDoc, value: PdfValue | null | undefined): string => {
  const ref = refOf(value ?? null);
  const data = ref === null ? null : doc.decoded(ref);
  return data instanceof Uint8Array ? latin1.decode(data) : "";
};

/** Each sheet's slides, by the words their forms draw, in the order the sheet draws them. */
function sheetWords(doc: ObjectDoc): string[][] {
  return pageTree(doc).map((page) => {
    const ops = dataOf(doc, page.dict.get("Contents"));
    const xobjects = dictOf(resolve(doc, dictOf(resolve(doc, page.resources))?.get("XObject")));
    return [...ops.matchAll(/\/(S\d+) Do/gu)].map((m) => {
      const drawn = dataOf(doc, xobjects?.get(m[1] ?? ""));
      return /\((card \d+)\)/u.exec(drawn)?.[1] ?? "";
    });
  });
}

describe("a handout written from slide pages", () => {
  it("sets three slides a Letter sheet in order, each slide's own drawing as a form", async () => {
    const slides = await opened(slidesPdf(7, WIDE));
    const handout = writeHandout(slides, [1, 2, 3, 5, 6, 7, 8], { perPage: 3, lines: true, paper: "Letter" });
    expect(handout).not.toBeNull();
    const doc = await opened(handout?.bytes ?? new Uint8Array());
    const pages = pageTree(doc);
    expect(pages.map((p) => p.boxes.media)).toEqual([...Array(3)].map(() => [0, 0, 612, 792]));
    expect(sheetWords(doc)).toEqual([
      ["card 1", "card 2", "card 3"],
      ["card 4", "card 5", "card 6"],
      ["card 7"],
    ]);
    const ops = dataOf(doc, pages[1]?.dict.get("Contents"));
    // The slide numbers are the deck's, with the hidden fourth left out.
    expect([...ops.matchAll(/\((\d+)\) Tj/gu)].map((m) => m[1])).toEqual(["5", "6", "7"]);
  });

  it("rules lines beside each of three slides, 8 mm apart, clear of the slide and inside the margins", () => {
    const layout = handoutLayout(3, WIDE, { perPage: 3, lines: true, paper: "Letter" });
    expect(layout.rulesAt).toBe("beside");
    expect(layout.rulesEach).toBeGreaterThanOrEqual(6);
    for (const p of layout.sheets[0] ?? []) {
      expect(p.box.w / p.box.h).toBeCloseTo(960 / 540, 5);
      expect(p.rules).toHaveLength(layout.rulesEach);
      for (const [i, r] of p.rules.entries()) {
        expect(r.x0).toBeGreaterThan(p.box.x + p.box.w);
        expect(r.x1).toBeLessThanOrEqual(612 - MARGIN + 1e-6);
        if (i > 0) expect((p.rules[i - 1]?.y ?? 0) - r.y).toBeCloseTo(LINE_SPACING, 5);
      }
    }
  });

  it.each([1, 2, 4, 6, 9] as const)(
    "puts %i slides a sheet with lines under each, inside the margins, no line through a slide",
    (perPage: SlidesPerPage) => {
      for (const paper of ["A4", "Letter"] as const) {
        const [w, h] = PAPER[paper];
        const layout = handoutLayout(9, [720, 540], { perPage, lines: true, paper });
        expect(layout.sheets).toHaveLength(Math.ceil(9 / perPage));
        expect(layout.rulesAt).toBe("under");
        expect(layout.rulesEach).toBeGreaterThanOrEqual(2);
        const placed = layout.sheets.flat();
        expect(placed.map((p) => p.slide)).toEqual([0, 1, 2, 3, 4, 5, 6, 7, 8]);
        for (const p of placed) {
          expect(p.box.x).toBeGreaterThanOrEqual(MARGIN - 1e-6);
          expect(p.box.y).toBeGreaterThanOrEqual(MARGIN - 1e-6);
          expect(p.box.x + p.box.w).toBeLessThanOrEqual(w - MARGIN + 1e-6);
          expect(p.box.y + p.box.h).toBeLessThanOrEqual(h - MARGIN + 1e-6);
          for (const r of p.rules) {
            expect(r.y).toBeLessThan(p.box.y);
            expect(r.y).toBeGreaterThanOrEqual(MARGIN - 1e-6);
          }
        }
      }
    },
  );

  it("centres each slide in its cell with no lines, and keeps its shape", () => {
    const layout = handoutLayout(4, [720, 540], { perPage: 4, lines: false, paper: "A4" });
    expect(layout.rulesAt).toBeNull();
    const boxes = (layout.sheets[0] ?? []).map((p) => p.box);
    expect(boxes).toHaveLength(4);
    for (const b of boxes) expect(b.w / b.h).toBeCloseTo(720 / 540, 5);
    // Across, then down: the second slide is right of the first, the third under it.
    expect(boxes[1]?.x).toBeGreaterThan((boxes[0]?.x ?? 0) + (boxes[0]?.w ?? 0));
    expect(boxes[2]?.y).toBeLessThan(boxes[0]?.y ?? 0);
  });
});
