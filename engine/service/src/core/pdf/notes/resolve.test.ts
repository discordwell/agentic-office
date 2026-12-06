// Where a new note's quoted words are found: pdf_read and ao's pages print a block's text as its lines joined by
// one space, so words quoted from it can run over a line break.
import { FB_VIEW } from "@agentic-office/contracts/pdf-view";
import { expect, test } from "vitest";
import { openObjects } from "../objects/index.ts";
import { buildPdf, streamBody } from "../objects/testing/build.ts";
import { readPdf, type PdfModel } from "../read/index.ts";
import { fakeEngineDoc } from "../read/testing/engine.ts";
import { countingAnchors, noForm } from "../read/testing/index.ts";
import { resolveNotes } from "./resolve.ts";

/** One Letter page whose text is a three-line paragraph at 10 pt, a glyph half an em wide (read/testing/engine.ts). */
async function notice(): Promise<PdfModel> {
  const bytes = buildPdf(
    [
      { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
      { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 612 792] >>" },
      { num: 3, body: "<< /Type /Page /Parent 2 0 R /Contents 4 0 R >>" },
      { num: 4, body: streamBody("", "") },
    ],
    "/Root 1 0 R",
  );
  const opened = await openObjects(bytes);
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  const runs = [
    "The board will hear comments on",
    "the proposed fee in the Board",
    "Room at 6 pm.",
  ].map((text, i) => ({ text, x: 72, baseline: 110 + 12 * i }));
  return readPdf(
    { doc: opened.doc, engine: fakeEngineDoc([{ runs }]) },
    { anchors: countingAnchors(), form: noForm },
  );
}

test("a quote that runs over a line break of its block is found, and the note sits where its words start", async () => {
  const m = await notice();
  expect(m.pages[0]?.blocks.map((b) => b.text)).toEqual([
    "The board will hear comments on the proposed fee in the Board Room at 6 pm.",
  ]);
  const r = resolveNotes(
    m,
    m,
    { base: 0, items: [{ note: "Which fee?", at: { text: "comments on the proposed fee" } }] },
    FB_VIEW,
  );
  if (!r.ok) throw new Error(JSON.stringify(r.reason));
  const on = r.ops[0]?.op === "note" ? r.ops[0].on : null;
  // "comments" is the 21st character of the first line, which starts at 72 pt and sets each glyph 5 pt on.
  expect(on).toMatchObject({
    page: m.pages[0]?.key,
    top: 103,
    quoted: "comments on the proposed fee",
  });
  expect(on !== null && "x" in on ? Math.abs(on.x - 172) : Infinity).toBeLessThan(3);
});

/** One Letter page with no text, as a scan without a text layer, holding a reviewer's note at its top right. */
async function scan(): Promise<PdfModel> {
  const bytes = buildPdf(
    [
      { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
      { num: 2, body: "<< /Type /Pages /Kids [3 0 R] /Count 1 /MediaBox [0 0 612 792] >>" },
      { num: 3, body: "<< /Type /Page /Parent 2 0 R /Contents 4 0 R /Annots [5 0 R] >>" },
      { num: 4, body: streamBody("", "") },
      {
        num: 5,
        body: "<< /Type /Annot /Subtype /Text /Rect [540 740 560 760] /Contents (Is this the whole file?) /T (Ada) >>",
      },
    ],
    "/Root 1 0 R",
  );
  const opened = await openObjects(bytes);
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  return readPdf(
    { doc: opened.doc, engine: fakeEngineDoc([{}]) },
    { anchors: countingAnchors(), form: noForm },
  );
}

test("a page with no words to quote takes a note at a share of the way down it", async () => {
  const m = await scan();
  const r = resolveNotes(
    m,
    m,
    { base: 0, items: [{ note: "Ask for the clipping.", spot: { page: "1", down: 0.5 } }] },
    FB_VIEW,
  );
  if (!r.ok) throw new Error(JSON.stringify(r.reason));
  expect(r.ops[0]?.op === "note" ? r.ops[0].on : null).toMatchObject({
    page: m.pages[0]?.key,
    top: 396,
  });
});

test("a new note names another note's anchor to go beside it", async () => {
  const m = await scan();
  const theirs = m.notes[0]?.anchor ?? "";
  const r = resolveNotes(
    m,
    m,
    { base: 0, items: [{ note: "Yes, all of it.", field: `{${theirs}}` }] },
    FB_VIEW,
  );
  if (!r.ok) throw new Error(JSON.stringify(r.reason));
  expect(r.ops[0]?.op === "note" ? r.ops[0].on : null).toMatchObject({
    page: m.pages[0]?.key,
    x: 540,
    top: 32,
  });
});

test("a quote inside one line is placed on that line, and one the page lacks is refused", async () => {
  const m = await notice();
  const r = resolveNotes(
    m,
    m,
    { base: 0, items: [{ note: "x", at: { text: "proposed fee" } }] },
    FB_VIEW,
  );
  expect(r.ok && r.ops[0]?.op === "note" ? r.ops[0].on : null).toMatchObject({ top: 115 });
  const missing = resolveNotes(
    m,
    m,
    { base: 0, items: [{ note: "x", at: { text: "Board Hall" } }] },
    FB_VIEW,
  );
  expect(missing.ok ? null : missing.reason.code).toBe("quote_not_found");
});
