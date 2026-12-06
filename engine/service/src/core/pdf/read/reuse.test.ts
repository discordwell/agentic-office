// A read of a file written from one read before reads again only the pages the write changed: a save reads the file,
// appends a revision and reads it again, so a note on one page would cost a pass of PDFium over every page. A read that
// names no earlier file reads every page.
import { describe, expect, test } from "vitest";
import type { EngineDoc } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import {
  dictOf,
  openObjects,
  pdfArray,
  pdfDict,
  pdfName,
  pdfRef,
  pdfStream,
  type ObjectDoc,
} from "../objects/index.ts";
import { buildPdf, streamBody } from "../objects/testing/build.ts";
import { fakeEngineDoc } from "./testing/engine.ts";
import { countingAnchors, noForm } from "./testing/index.ts";
import { readPdf } from "./read.ts";

async function open(bytes: Uint8Array): Promise<ObjectDoc> {
  const o = await openObjects(bytes);
  if (!o.ok) throw new Error(JSON.stringify(o.refusal));
  return o.doc;
}

/** Reads `doc` after `earlier` with a fake engine of two pages of text; the pages whose characters it read. */
async function readsOf(doc: ObjectDoc, earlier: ObjectDoc | null): Promise<number[]> {
  const inner = fakeEngineDoc([
    { runs: [{ text: "The first page", x: 72, baseline: 100 }] },
    { runs: [{ text: "The second page", x: 72, baseline: 100 }] },
  ]);
  const reads: number[] = [];
  const engine: EngineDoc = {
    ...inner,
    chars: (page) => {
      reads.push(page + 1);
      return inner.chars(page);
    },
  };
  const m = await readPdf({ doc, engine }, { anchors: countingAnchors(), form: noForm, earlier });
  expect(m.pages.map((p) => p.lines[0]?.text)).toEqual(["The first page", "The second page"]);
  return reads;
}

const PAGE = (contents: number): string =>
  `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents ${contents} 0 R /Resources << >> >>`;

describe("a file read again after a write", () => {
  test("takes over the reads of pages the write left alone, and reads again a page whose content it changed", async () => {
    const base = await open(
      buildPdf(
        [
          { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
          { num: 2, body: "<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>" },
          { num: 3, body: PAGE(5) },
          { num: 4, body: PAGE(6) },
          { num: 5, body: streamBody("", "BT ET") },
          { num: 6, body: streamBody("", "BT ET") },
        ],
        "/Root 1 0 R",
      ),
    );
    expect(await readsOf(base, null)).toEqual([1, 2]);
    // A note's revision: page 2's dictionary gains /Annots; its content is kept.
    const note = pdfDict([
      ["Type", pdfName("Annot")],
      ["Subtype", pdfName("Text")],
    ]);
    const page2 = dictOf(base.get("4 0" as ObjRef)) ?? new Map();
    const annotated = base.append(
      [
        { ref: "9 0" as ObjRef, value: note, why: "note" },
        {
          ref: "4 0" as ObjRef,
          value: pdfDict([...page2, ["Annots", pdfArray([pdfRef("9 0" as ObjRef)])]]),
          why: "note",
        },
      ],
      new Set([9]),
    );
    const grown = await open(annotated.bytes);
    expect(await readsOf(grown, base)).toEqual([]);
    expect(await readsOf(grown, null)).toEqual([1, 2]);
    // A revision that rewrites page 1's content stream.
    const stroke = pdfStream([], new TextEncoder().encode("BT ET"));
    const redrawn = await open(
      grown.append([{ ref: "5 0" as ObjRef, value: stroke, why: "fill" }]).bytes,
    );
    expect(await readsOf(redrawn, grown)).toEqual([1]);
    // A file that starts again from the first revision, as a fold of withdrawn notes does, read after the file that
    // redrew page 1: that page is read again, the other taken over.
    const again = await open(
      base.append([{ ref: "9 0" as ObjRef, value: note, why: "note" }], new Set([9])).bytes,
    );
    expect(await readsOf(again, redrawn)).toEqual([1]);
  });
});
