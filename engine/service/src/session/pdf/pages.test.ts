// The file a page list wrote, read again, is held to the list: that many pages, in that order, each with its turn and
// its source's crop box. A file that reads back otherwise is never handed over, and the reason names the page.
import { beforeAll, expect, it } from "vitest";
import type { PdfEffect } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { openObjects } from "../../core/pdf/objects/index.ts";
import { buildPdf } from "../../core/pdf/objects/testing/build.ts";
import { pageTree, type PdfModel } from "../../core/pdf/read/index.ts";
import { pagesFault } from "./pages.ts";
import type { Paged } from "./types.ts";

/** A file of two pages of different sizes, the second turned, as a cold read finds it. */
let read: PdfModel;
beforeAll(async () => {
  const page = (keys: string): string => `<< /Type /Page /Parent 2 0 R ${keys} >>`;
  const opened = await openObjects(
    buildPdf(
      [
        { num: 1, body: "<< /Type /Catalog /Pages 2 0 R >>" },
        { num: 2, body: "<< /Type /Pages /Kids [3 0 R 4 0 R] /Count 2 >>" },
        { num: 3, body: page("/MediaBox [0 0 300 400]") },
        { num: 4, body: page("/MediaBox [0 0 500 200] /CropBox [0 0 500 180] /Rotate 90") },
      ],
      "/Root 1 0 R",
    ),
  );
  if (!opened.ok) throw new Error(JSON.stringify(opened.refusal));
  read = { pages: pageTree(opened.doc) } as unknown as PdfModel;
});

const wanted = (rotate: 0 | 90, crop: number, count = 2): Paged =>
  ({
    pages: [
      { crop: [0, 0, 300, 400], rotate: 0 },
      { crop: [0, 0, 500, crop], rotate },
    ].slice(0, count),
  }) as unknown as Paged;
const inOrder = (...pages: string[]): PdfEffect => ({ pageOrder: pages as ObjRef[] }) as unknown as PdfEffect;

it("holds the written file to the list's pages, order, turns and crop boxes, and names what differs", () => {
  const [one = "", two = ""] = read.pages.map((p) => p.key);
  expect(pagesFault(wanted(90, 180), read, inOrder(one, two))).toBeNull();
  expect(pagesFault(wanted(90, 180, 1), read, inOrder(one, two))).toBe("pages: the list has 1, the file read back has 2");
  expect(pagesFault(wanted(90, 180), read, inOrder(two, one))).toBe(`pages: page 1 reads back as ${one}, written as ${two}`);
  expect(pagesFault(wanted(0, 180), read, inOrder(one, two))).toBe("pages: page 2 turns 90, the list asks 0");
  expect(pagesFault(wanted(90, 200), read, inOrder(one, two))).toContain("page 2's crop box reads back as [0 0 500 180]");
});
