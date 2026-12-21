// A drawing's own pages put in another order: the pages, the bookmarks and the tags stand in it, each bookmark opening
// the page it opened before, and an order that does not name every page once is none.
import { expect, test } from "vitest";
import { arrayOf, dictOf, openObjects, type ObjectDoc } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { displaySize, pageTree } from "../read/pages.ts";
import { catalogOf, resolve, textString } from "../read/index.ts";
import { readOutline } from "../read/outline.ts";
import { reordered } from "./index.ts";

const NAMES = ["first", "second", "third"];

/** Three pages, 3 0 R to 5 0 R, each with a bookmark, 10 0 R to 12 0 R, and a tag, 21 0 R to 23 0 R, of its name. */
const OBJECTS: readonly BuildObject[] = [
  { num: 1, body: "<< /Type /Catalog /Pages 2 0 R /Outlines 9 0 R /StructTreeRoot 20 0 R >>" },
  { num: 2, body: "<< /Type /Pages /Kids [3 0 R 4 0 R 5 0 R] /Count 3 >>" },
  ...NAMES.map((_, i) => ({
    num: 3 + i,
    body: `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 ${100 + i} 200] /Contents 6 0 R /Resources << >> >>`,
  })),
  { num: 6, body: streamBody("", "q Q") },
  { num: 9, body: "<< /Type /Outlines /First 10 0 R /Last 12 0 R /Count 3 >>" },
  ...NAMES.map((name, i) => ({
    num: 10 + i,
    body: `<< /Title (${name}) /Parent 9 0 R${i > 0 ? ` /Prev ${9 + i} 0 R` : ""}${i < 2 ? ` /Next ${11 + i} 0 R` : ""} /Dest [${3 + i} 0 R /Fit] >>`,
  })),
  { num: 20, body: "<< /Type /StructTreeRoot /K [21 0 R 22 0 R 23 0 R] >>" },
  ...NAMES.map((name, i) => ({
    num: 21 + i,
    body: `<< /Type /StructElem /S /Sect /T (${name}) /P 20 0 R /K [<< /Type /MCR /Pg ${3 + i} 0 R /MCID 0 >>] >>`,
  })),
];
const drawing = (): Uint8Array => buildPdf(OBJECTS, "/Root 1 0 R");

const widths = (doc: ObjectDoc): number[] => pageTree(doc).map((p) => displaySize(p).w);

/** Each bookmark's title and the place, from 0, of the page it opens. */
const marks = (doc: ObjectDoc): [string, number][] => {
  const pages = pageTree(doc);
  return readOutline(doc, pages).map(({ title, target }) => [
    title,
    target !== null && "page" in target ? pages.findIndex((p) => p.key === target.page) : -1,
  ]);
};

const tags = (doc: ObjectDoc): (string | null)[] => {
  const root = dictOf(resolve(doc, dictOf(catalogOf(doc))?.get("StructTreeRoot")));
  return (arrayOf(resolve(doc, root?.get("K"))) ?? []).map((k) => {
    const title = dictOf(resolve(doc, k))?.get("T");
    return title?.t === "str" ? textString(title.v) : null;
  });
};

test("puts the pages, their bookmarks and their tags in the order given", async () => {
  const opened = await openObjects(drawing());
  if (!opened.ok) throw new Error("the drawing does not open");
  const bytes = reordered(opened.doc, [0, 2, 1]);
  const made = await openObjects(bytes ?? new Uint8Array());
  if (!made.ok) throw new Error("the reordered file does not open");
  expect(widths(made.doc)).toEqual([100, 102, 101]);
  expect(marks(made.doc)).toEqual([
    ["first", 0],
    ["third", 1],
    ["second", 2],
  ]);
  expect(tags(made.doc)).toEqual(["first", "third", "second"]);
});

test("gives nothing for an order that does not name every page once", async () => {
  const opened = await openObjects(drawing());
  if (!opened.ok) throw new Error("the drawing does not open");
  for (const order of [[0, 1], [0, 1, 1], [0, 1, 3]]) expect(reordered(opened.doc, order)).toBeNull();
});
