// Notes beside what they are about: a printed note level with its box, not in the nearest free space rows away; the
// same places for notes taken off and written again in another order; and an icon at the short line it is about, not
// in the margin far from it.
import type { PdfAnnotateItem } from "@agentic-office/contracts";
import { FB_VIEW } from "@agentic-office/contracts/pdf-view";
import type { OpId, PdfOp, Rect } from "@agentic-office/types";
import { describe, expect, test } from "vitest";
import { arrayOf, dictOf, openObjects, type ObjectDoc } from "../objects/index.ts";
import { buildPdf, streamBody } from "../objects/testing/build.ts";
import { readPdf, textString, type PdfModel } from "../read/index.ts";
import { fakeEngineDoc, type FakePage, type TextRun } from "../read/testing/engine.ts";
import { countingAnchors, noForm } from "../read/testing/index.ts";
import { placeSave } from "./printed-place.ts";
import { resolveNotes } from "./resolve.ts";
import { buildNotes } from "./write.ts";

const H = 792;

/** Letter pages that draw what `drawn` gives each, the first holding `annot` when given. */
async function opened(
  drawn: readonly FakePage[],
  annot: string | null = null,
): Promise<{ doc: ObjectDoc; model: PdfModel }> {
  const kids = drawn.map((_, i) => `${10 + i} 0 R`).join(" ");
  const pages = drawn.map((_, i) => ({
    num: 10 + i,
    body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 ${H}] /Contents 4 0 R${i === 0 && annot !== null ? " /Annots [5 0 R]" : ""} >>`,
  }));
  const r = await openObjects(
    buildPdf(
      [
        { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
        { num: 2, body: `<< /Type /Pages /Kids [${kids}] /Count ${drawn.length} >>` },
        { num: 4, body: streamBody("", "") },
        ...(annot === null ? [] : [{ num: 5, body: annot }]),
        ...pages,
      ],
      "/Root 1 0 R",
    ),
  );
  if (!r.ok) throw new Error(JSON.stringify(r.refusal));
  const model = await readPdf(
    { doc: r.doc, engine: fakeEngineDoc(drawn) },
    { anchors: countingAnchors(), form: noForm },
  );
  return { doc: r.doc, model };
}

/** The note ops for `items`, as pdf.annotate resolves them on the model. */
function opsOf(model: PdfModel, items: readonly PdfAnnotateItem[]): PdfOp[] {
  const r = resolveNotes(model, model, { base: 0, items }, FB_VIEW);
  if (!r.ok) throw new Error(JSON.stringify(r.reason));
  return [...r.ops];
}

const by = { author: "", date: "2026-11-30T00:00:00.000Z" };

/** Each added note's mark in display space, by its op, as the update writes its /Rect. */
function marksOf(doc: ObjectDoc, model: PdfModel, ops: readonly PdfOp[]): Map<number, Rect> {
  const steps = ops.map((note, i) => ({ op: (i + 1) as OpId, note, by })) as never;
  const built = buildNotes(doc, model, steps, 0);
  if (typeof built === "string" || "unplaced" in built) throw new Error(JSON.stringify(built));
  const out = new Map<number, Rect>();
  for (const c of built.changes) {
    const d = dictOf(c.value);
    const nm = d?.get("NM");
    const op = nm?.t === "str" ? /-op(\d+)/u.exec(textString(nm.v))?.[1] : undefined;
    const r = (arrayOf(d?.get("Rect")) ?? []).map((v) => (v.t === "num" ? v.v : 0));
    const [x0 = 0, y0 = 0, x1 = 0, y1 = 0] = r;
    if (op !== undefined) out.set(Number(op), { x0, top: H - y1, x1, bottom: H - y0 });
  }
  return out;
}

const level = (a: Rect, b: Rect): boolean => a.top < b.bottom && b.top < a.bottom;

describe("a printed note about a box in a dense page", () => {
  test("shrinks its text to sit level with the box in the margin, rather than rows away at 9 pt", async () => {
    const row =
      "Text that runs across the whole column of this page, as a report's body does here.";
    const runs: TextRun[] = Array.from({ length: 42 }, (_, i) => ({
      text: row,
      x: 100,
      baseline: 100 + 14 * i,
    }));
    const { doc, model } = await opened([{ runs }]);
    const page = model.pages[0];
    if (page === undefined) throw new Error("no page");
    const box = { x0: 300, top: 300, x1: 400, bottom: 312 };
    const text = "Kept back under section 9(c) of the rules";
    const p = placeSave(model, doc, [{ page, target: box, text, box: false }]).placed[0];
    if (p === undefined || "fits" in p) throw new Error("not placed");
    // Level with the box, in the margin left or right of the column.
    expect(level(p.box, box)).toBe(true);
    expect(p.box.x1 <= 100 || p.box.x0 >= 511).toBe(true);
  });
});

/** Two short lines 12 points apart, the second's words right under the first's. */
const twoNames: FakePage = {
  runs: [
    { text: "First name on the list", x: 72, baseline: 100 },
    { text: "Second name on the list", x: 72, baseline: 112 },
  ],
};

describe("several notes in one save", () => {
  test("land in the same places whatever order their lines are in", async () => {
    const { doc, model } = await opened([twoNames]);
    const first = { note: "One.", at: { text: "First name", page: "1" } };
    const second = { note: "Two.", at: { text: "Second name", page: "1" } };
    const a = marksOf(doc, model, opsOf(model, [first, second]));
    const b = marksOf(doc, model, opsOf(model, [second, first]));
    expect([b.get(2), b.get(1)]).toEqual([a.get(1), a.get(2)]);
  });

  test("on two pages alike take the same place on each page", async () => {
    const { doc, model } = await opened([twoNames, twoNames]);
    const ops = opsOf(model, [
      { note: "One.", at: { text: "First name", page: "1" } },
      { note: "Two.", at: { text: "First name", page: "2" } },
    ]);
    const m = marksOf(doc, model, ops);
    expect(m.get(2)).toEqual(m.get(1));
  });

  test("take the room of a note of ours the same save removes", async () => {
    const fresh = await opened([twoNames]);
    const once = marksOf(
      fresh.doc,
      fresh.model,
      opsOf(fresh.model, [{ note: "One.", at: { text: "First name", page: "1" } }]),
    );
    const r = once.get(1);
    if (r === undefined) throw new Error("no first mark");
    const annot = `<< /Type /Annot /Subtype /Text /Rect [${r.x0} ${H - r.bottom} ${r.x1} ${H - r.top}] /Contents (Old.) /NM (ao-2026-11-29T00:00:00.000Z-op1) >>`;
    const { doc, model } = await opened([twoNames], annot);
    const old = model.notes[0]?.anchor ?? "";
    const ops = opsOf(model, [
      { remove: old, expect: "Old." },
      { note: "One.", at: { text: "First name", page: "1" } },
    ]);
    expect(marksOf(doc, model, ops).get(2)).toEqual(r);
  });
});

describe("a note's icon at the start of a long line", () => {
  test("goes in the margin beside the words, not at the line's far end", async () => {
    const row = "Opening words of a long line that runs on across the page to its far end.";
    const { doc, model } = await opened([
      { runs: [0, 1, 2].map((i) => ({ text: row, x: 72, baseline: 100 + 12 * i })) },
    ]);
    const words = model.pages[0]?.lines[1]?.rect;
    if (words === undefined) throw new Error("no line");
    const at = { text: "Opening words", page: "1", occurrence: 2 };
    const m = marksOf(doc, model, opsOf(model, [{ note: "Why?", at }]));
    const icon = m.get(1);
    if (icon === undefined) throw new Error("no icon");
    expect(level(icon, words)).toBe(true);
    expect(icon.x1).toBeLessThanOrEqual(words.x0);
  });
});

describe("a note's icon at quoted words of a short line", () => {
  test("sits just after the words, level with them, not in the page margin", async () => {
    const { doc, model } = await opened([
      {
        runs: [
          { text: "The section that follows the heading runs on.", x: 72, baseline: 100 },
          { text: "7.1 Parking.", x: 72, baseline: 160 },
          { text: "The section that follows the heading runs on.", x: 72, baseline: 220 },
        ],
      },
    ]);
    const words = model.pages[0]?.lines[1]?.rect;
    if (words === undefined) throw new Error("no heading");
    const m = marksOf(
      doc,
      model,
      opsOf(model, [{ note: "Was 7.2.", at: { text: "Parking.", page: "1" } }]),
    );
    const icon = m.get(1);
    if (icon === undefined) throw new Error("no icon");
    expect(level(icon, words)).toBe(true);
    expect(icon.x0 - words.x1).toBeGreaterThanOrEqual(0);
    expect(icon.x0 - words.x1).toBeLessThan(12);
  });
});
