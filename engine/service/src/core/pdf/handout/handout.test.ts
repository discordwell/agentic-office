// A handout of slide pages given as a PDF: so many slides a sheet in order, each its own drawing in its own shape inside
// the margins, its number beside it, and ruled lines beside or under it, never through it.
import { expect, test } from "vitest";
import { dictOf, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { buildPdf, streamBody } from "../objects/testing/build.ts";
import { pageTree, resolve } from "../read/index.ts";
import { opened } from "../testing/form.ts";
import { handoutLayout, LINE_SPACING, MARGIN, PAPER, writeHandout } from "./index.ts";

/** `n` slide pages, page k printing "card k". */
const slides = (n: number): Promise<ObjectDoc> => {
  const each = Array.from({ length: n }, (_, k) => k);
  return opened(
    buildPdf(
      [
        { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
        { num: 2, body: `<< /Type /Pages /Kids [${each.map((k) => `${10 + 2 * k} 0 R`).join(" ")}] /Count ${n} >>` },
        { num: 3, body: "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" },
        ...each.flatMap((k) => [
          { num: 10 + 2 * k, body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 960 540] /Contents ${11 + 2 * k} 0 R /Resources << /Font << /F1 3 0 R >> >> >>` },
          { num: 11 + 2 * k, body: streamBody("", `BT /F1 40 Tf 80 300 Td (card ${k + 1}) Tj ET`) },
        ]),
      ],
      "/Root 1 0 R",
    ),
  );
};
const dataOf = (doc: ObjectDoc, value: PdfValue | null | undefined): string => {
  const ref = refOf(value ?? null);
  const data = ref === null ? null : doc.decoded(ref);
  return data instanceof Uint8Array ? new TextDecoder("latin1").decode(data) : "";
};

test("three slides go on a sheet in order, each its own drawing, with the numbers they have in the deck", async () => {
  const doc = await opened(writeHandout(await slides(7), [1, 2, 3, 5, 6, 7, 8], { perPage: 3, lines: true, paper: "Letter" })?.bytes ?? new Uint8Array());
  const sheets = pageTree(doc).map((page) => {
    const ops = dataOf(doc, page.dict.get("Contents"));
    const drawn = dictOf(resolve(doc, dictOf(resolve(doc, page.resources))?.get("XObject")));
    return [page.boxes.media.slice(2), [...ops.matchAll(/\/(S\d+) Do/gu)].map((m) => /card (\d+)/u.exec(dataOf(doc, drawn?.get(m[1] ?? "")))?.[1]).join(" "), [...ops.matchAll(/\((\d+)\) Tj/gu)].map((m) => m[1]).join(" ")];
  });
  expect(sheets).toEqual([[[612, 792], "1 2 3", "1 2 3"], [[612, 792], "4 5 6", "5 6 7"], [[612, 792], "7", "8"]]);
});

test.each([[1, "under"], [2, "under"], [3, "beside"], [4, "under"], [6, "under"], [9, "under"]] as const)("%i slides a sheet keep their shape inside the margins, with lines %s each", (perPage, where) => {
  for (const paper of ["A4", "Letter"] as const) {
    const [w, h] = PAPER[paper];
    const layout = handoutLayout(9, [720, 540], { perPage, lines: true, paper });
    const placed = layout.sheets.flat();
    expect([layout.rulesAt, layout.sheets.length, placed.map((p) => p.slide)]).toEqual([where, Math.ceil(9 / perPage), [0, 1, 2, 3, 4, 5, 6, 7, 8]]);
    for (const { box, rules } of placed) {
      expect(box.w / box.h).toBeCloseTo(4 / 3, 5);
      expect(Math.min(box.x, box.y, w - box.x - box.w, h - box.y - box.h)).toBeGreaterThanOrEqual(MARGIN - 1e-6);
      expect(rules.length).toBeGreaterThanOrEqual(2);
      for (const [i, r] of rules.entries()) {
        expect(where === "beside" ? r.x0 > box.x + box.w && r.x1 <= w - MARGIN + 1e-6 : r.y < box.y && r.y >= MARGIN - 1e-6).toBe(true);
        if (i > 0) expect((rules[i - 1]?.y ?? 0) - r.y).toBeCloseTo(LINE_SPACING, 5);
      }
    }
  }
});

test("without lines the slides go across the sheet and then down", () => {
  const layout = handoutLayout(4, [720, 540], { perPage: 4, lines: false, paper: "A4" });
  const [a, b, c] = (layout.sheets[0] ?? []).map((p) => p.box);
  expect([layout.rulesAt, (b?.x ?? 0) > (a?.x ?? 0) + (a?.w ?? 0), (c?.y ?? 0) < (a?.y ?? 0)]).toEqual([null, true, true]);
});
