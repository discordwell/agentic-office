// A file a program wrote anew, held against the file it was made from: a page that draws the same in both is read once,
// under whatever numbers its objects stand, and one that may draw otherwise is read again.
import { describe, expect, test } from "vitest";
import type { EngineDoc } from "@agentic-office/contracts";
import { openObjects, type ObjectDoc } from "../objects/index.ts";
import { buildPdf, streamBody } from "../objects/testing/build.ts";
import { fakeEngineDoc } from "./testing/engine.ts";
import { countingAnchors, noForm } from "./testing/index.ts";
import { readPdf } from "./read.ts";

async function open(bytes: Uint8Array): Promise<ObjectDoc> {
  const o = await openObjects(bytes);
  if (!o.ok) throw new Error(JSON.stringify(o.refusal));
  return o.doc;
}

interface Page {
  readonly text: string;
  readonly content: string;
}
const [ONE, TWO, THREE]: readonly [Page, Page, Page] = [
  { text: "Tea", content: "BT /F1 12 Tf (Tea) Tj ET" },
  { text: "Coffee", content: "BT /F1 12 Tf (Coffee) Tj ET" },
  { text: "Mint tea", content: "BT /F2 12 Tf (Mint tea) Tj ET" },
];

/** A file of these pages, its objects numbered from `from`, its pages' shared resources naming these fonts. */
const fileOf = (pages: readonly Page[], from: number, width: string, fonts: readonly string[]): Promise<ObjectDoc> => {
  const [tree, shared] = [from, from + 1];
  const at = (i: number): number => from + 2 + i * 2;
  return open(
    buildPdf(
      [
        { num: 1, body: `<< /Type /Catalog /Pages ${tree} 0 R >>` },
        { num: tree, body: `<< /Type /Pages /Kids [${pages.map((_, i) => `${at(i)} 0 R`).join(" ")}] /Count ${pages.length} >>` },
        { num: shared, body: `<< /Font << ${fonts.map((f, i) => `/F${i + 1} << /Type /Font /Subtype /Type1 /BaseFont /${f} >>`).join(" ")} >> >>` },
        ...pages.flatMap((p, i) => [
          { num: at(i), body: `<< /Type /Page /Parent ${tree} 0 R /MediaBox [0 0 ${width} 792] /Contents ${at(i) + 1} 0 R /Resources ${shared} 0 R >>` },
          { num: at(i) + 1, body: streamBody("", p.content) },
        ]),
      ],
      "/Root 1 0 R",
    ),
  );
};

/** Reads `doc` beside a file read before; the words of the pages whose characters it asked for, and of all its pages. */
async function readOf(doc: ObjectDoc, pages: readonly Page[], beside: ObjectDoc | null): Promise<{ asked: string[]; shown: (string | undefined)[] }> {
  const inner = fakeEngineDoc(pages.map((p) => ({ runs: [{ text: p.text, x: 72, baseline: 100 }] })));
  const asked: string[] = [];
  const engine: EngineDoc = {
    ...inner,
    chars: (page) => {
      asked.push(pages[page]?.text ?? "");
      return inner.chars(page);
    },
  };
  const m = await readPdf({ doc, engine }, { anchors: countingAnchors(), form: noForm, beside });
  return { asked, shown: m.pages.map((p) => p.lines[0]?.text) };
}

describe("a file read beside another", () => {
  test("reads again only the pages that may draw otherwise, wherever they stand and whatever their objects' numbers", async () => {
    const was = [ONE, TWO, THREE];
    const old = await fileOf(was, 40, "595.303937", ["Helvetica"]);
    // The first page is gone, the numbers are others and rounded, and a font has come in that the third page names.
    const now = [TWO, THREE];
    const anew = await fileOf(now, 7, "595.30396", ["Helvetica", "Courier"]);
    expect(await readOf(anew, now, null)).toEqual({ asked: ["Coffee", "Mint tea"], shown: ["Coffee", "Mint tea"] });
    expect(await readOf(old, was, anew)).toEqual({ asked: ["Tea", "Mint tea"], shown: ["Tea", "Coffee", "Mint tea"] });
  });

  test("reads a page again whose font has become another under the same name", async () => {
    const now = await fileOf([ONE], 7, "595", ["Courier"]);
    await readOf(now, [ONE], null);
    expect((await readOf(await fileOf([ONE], 7, "595", ["Helvetica"]), [ONE], now)).asked).toEqual(["Tea"]);
  });
});
