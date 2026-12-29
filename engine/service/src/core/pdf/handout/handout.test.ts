// A handout of slide pages given as a PDF: so many slides a sheet in order, each its own drawing in its own shape inside
// the margins, its number beside it, and ruled lines beside or under it, never through it.
import { expect, test } from "vitest";
import { arrayOf, dictOf, nameOf, numOf, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { buildPdf, streamBody } from "../objects/testing/build.ts";
import { pageTree, resolve } from "../read/index.ts";
import { opened } from "../testing/form.ts";
import { handoutLayout, LINE_SPACING, MARGIN, PAPER, writeHandout } from "./index.ts";

/** `n` slide pages, page k printing "card k"; `keys`: more keys of a page, by its place from 0. */
const slides = (n: number, keys: readonly string[] = []): Promise<ObjectDoc> => {
  const each = Array.from({ length: n }, (_, k) => k);
  return opened(
    buildPdf(
      [
        { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
        { num: 2, body: `<< /Type /Pages /Kids [${each.map((k) => `${10 + 2 * k} 0 R`).join(" ")}] /Count ${n} >>` },
        { num: 3, body: "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" },
        ...each.flatMap((k) => [
          { num: 10 + 2 * k, body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 960 540] /Contents ${11 + 2 * k} 0 R /Resources << /Font << /F1 3 0 R >> >> ${keys[k] ?? ""} >>` },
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

test("a slide's link stands over the same words on the sheet, and opens its address or goes to the slide's place there; one to a slide the handout lacks goes", async () => {
  // Over the left half of each slide, foot to top.
  const link = (opens: string): string => `/Annots [<< /Type /Annot /Subtype /Link /Rect [0 0 480 540] ${opens} >>]`;
  const deck = await slides(3, [link("/A << /S /URI /URI (https://example.org/) >>"), link("/Dest [14 0 R /Fit]"), link("/Dest [99 0 R /Fit]")]);
  const doc = await opened(writeHandout(deck, [1, 2, 3], { perPage: 3, lines: false, paper: "Letter" })?.bytes ?? new Uint8Array());
  const [sheet] = pageTree(doc);
  const links = (arrayOf(resolve(doc, sheet?.dict.get("Annots"))) ?? []).map((a) => dictOf(resolve(doc, a)));
  const numbers = (v: PdfValue | null | undefined): number[] => (arrayOf(resolve(doc, v)) ?? []).flatMap((n) => numOf(resolve(doc, n)) ?? []);
  const boxes = handoutLayout(3, [960, 540], { perPage: 3, lines: false, paper: "Letter" }).sheets[0]?.map(({ box }) => box) ?? [];
  expect(links.map((l) => numbers(l?.get("Rect")).map((v) => Math.round(v)))).toEqual(boxes.slice(0, 2).map((b) => [b.x, b.y, b.x + b.w / 2, b.y + b.h].map((v) => Math.round(v))));
  expect(nameOf(resolve(doc, dictOf(resolve(doc, links[0]?.get("A")))?.get("S")))).toBe("URI");
  const to = arrayOf(resolve(doc, links[1]?.get("Dest")));
  expect([refOf(to?.[0]), Math.round(Math.max(...numbers(links[1]?.get("Dest"))))]).toEqual([sheet?.ref, Math.round((boxes[2]?.y ?? 0) + (boxes[2]?.h ?? 0))]);
});
