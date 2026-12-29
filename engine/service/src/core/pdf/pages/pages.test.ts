// Pages of one file and of others put into one list: each page as its own file has it, and what a file says of its
// pages (layers, the scripts of a form, bookmarks, tags) still true of the list.
import { expect, test } from "vitest";
import type { FileId, ListedPage } from "@agentic-office/types";
import { arrayOf, dictOf, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { buildPdf, streamBody, type BuildObject } from "../objects/testing/build.ts";
import { displaySize, pageTree } from "../read/pages.ts";
import { readOutline } from "../read/outline.ts";
import { at, catalogOf, resolve, textAt, textString } from "../read/values.ts";
import { opened } from "../testing/form.ts";
import { scriptNow } from "./names.ts";
import { reordered, writePages } from "./index.ts";

/** A file of these pages, each with its word; `tree` and `catalog` are more keys, `more` more objects from 50 on. */
const file = (pages: readonly { readonly word: string; readonly keys: string }[], { tree = "", catalog = "", more = [] }: { tree?: string; catalog?: string; more?: readonly BuildObject[] } = {}): Promise<ObjectDoc> =>
  opened(
    buildPdf(
      [
        { num: 1, body: `<< /Type /Catalog /Pages 2 0 R ${catalog} >>` },
        { num: 2, body: `<< /Type /Pages /Kids [${pages.map((_, k) => `${10 + 2 * k} 0 R`).join(" ")}] /Count ${pages.length} ${tree} >>` },
        { num: 3, body: "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>" },
        ...pages.flatMap((p, k) => [
          { num: 10 + 2 * k, body: `<< /Type /Page /Parent 2 0 R /Contents ${11 + 2 * k} 0 R /Resources << /Font << /F1 3 0 R >> ${/\/Properties/u.test(p.keys) ? p.keys : ""} >> ${/\/Properties/u.test(p.keys) ? "" : p.keys} >>` },
          { num: 11 + 2 * k, body: streamBody("", `BT /F1 12 Tf 72 72 Td (${p.word}) Tj ET`) },
        ]),
        ...more,
      ],
      "/Root 1 0 R",
    ),
  );
const wordsOn = (doc: ObjectDoc): string[] =>
  pageTree(doc).map((p) => {
    const ref = refOf(p.dict.get("Contents") ?? null);
    const data = ref === null ? null : doc.decoded(ref);
    return data instanceof Uint8Array ? (/\((\w+)\) Tj/u.exec(new TextDecoder("latin1").decode(data))?.[1] ?? "") : "";
  });

async function listed(own: ObjectDoc | null, others: readonly ObjectDoc[], pages: readonly ListedPage[]): Promise<ObjectDoc> {
  const attached = new Map(others.map((doc, i) => [`f${i}` as FileId, { name: `f${i}.pdf`, doc }]));
  const out = writePages({ own: own === null ? null : { name: "own.pdf", doc: own }, attached, pages });
  if (!out.ok) throw new Error(out.refusal.why);
  return opened(out.bytes);
}

test("a list of pages gives each its own size, turn and words, in the list's order, whichever file it is from", async () => {
  const own = await file([
    { word: "one", keys: "/MediaBox [0 0 200 300]" },
    { word: "two", keys: "/MediaBox [0 0 210 310] /Rotate 90" },
    { word: "three", keys: "/MediaBox [0 0 220 320]" },
  ]);
  const other = await file([{ word: "first", keys: "" }, { word: "second", keys: "" }], { tree: "/MediaBox [0 0 400 500] /Rotate 180" });
  const keys = pageTree(own).map((p) => p.key);
  const page = (k: number, turn: 0 | 90 | 180 | 270): ListedPage => ({ own: keys[k] ?? ("" as never), turn });
  const doc = await listed(own, [other], [page(2, 0), { file: "f0" as FileId, page: 2, turn: 90 }, page(1, 270), page(0, 90)]);
  expect(wordsOn(doc)).toEqual(["three", "second", "two", "one"]);
  expect(pageTree(doc).map((p) => [...p.boxes.media.slice(2), p.rotate])).toEqual([[220, 320, 0], [400, 500, 270], [210, 310, 0], [200, 300, 90]]);
});

/** A file of one page a list of layers, the layers from 50 on; `@Name` in the keys stands for a layer. */
function layered(pages: readonly (readonly string[])[], layers: Readonly<Record<string, string>>, config: string, catalog = ""): Promise<ObjectDoc> {
  const names = Object.keys(layers);
  const refs = (text: string): string => text.replace(/@(\w+)/gu, (_, n: string) => `${50 + names.indexOf(n)} 0 R`);
  return file(
    pages.map((held) => ({ word: "x", keys: refs(`/Properties << ${held.map((n) => `/${n} @${n}`).join(" ")} >>`) })),
    { tree: "/MediaBox [0 0 300 300]", catalog: refs(`/OCProperties << /OCGs [${names.map((n) => `@${n}`).join(" ")}] ${config} >> ${catalog}`), more: names.map((n, i) => ({ num: 50 + i, body: `<< /Type /OCG /Name (${n}) ${layers[n]} >>` })) },
  );
}
/** The first page of each file in one list: what the new file says of its layers, each by its name. */
async function layersOf(...docs: readonly ObjectDoc[]): Promise<unknown> {
  const doc = await listed(null, docs, docs.map((_, i) => ({ file: `f${i}` as FileId, page: 1, turn: 0 })));
  const plain = (v: PdfValue): unknown => {
    const name = refOf(v) === null ? null : textAt(doc, v, "Name");
    if (name !== null) return name;
    const r = resolve(doc, v);
    if (r?.t === "str") return textString(r.v);
    const keys = dictOf(r);
    return arrayOf(r)?.map(plain) ?? (keys === null ? r?.v : Object.fromEntries([...keys].map(([k, x]) => [k, plain(x)])));
  };
  const props = at(doc, catalogOf(doc), "OCProperties");
  return props === null ? null : plain(props);
}

test("a layer is on or off in the list as its own file opens it", async () => {
  const off = await layered([["Sumac", "Birch"]], { Sumac: "", Birch: "" }, "/D << /OFF [@Birch] >>");
  const base = await layered([["Cedar", "Elder"]], { Cedar: "", Elder: "" }, "/D << /BaseState /OFF /ON [@Elder] >>");
  expect(await layersOf(off, base)).toEqual({ OCGs: ["Sumac", "Birch", "Cedar", "Elder"], D: { OFF: ["Birch", "Cedar"] } });
  const action = await layered([["Hazel"]], { Hazel: "" }, "/D << >>", "/OpenAction << /S /SetOCGState /State [/OFF @Hazel] >>");
  expect(await layersOf(action)).toEqual({ OCGs: ["Hazel"], D: { OFF: ["Hazel"] } });
  expect(await layersOf(await layered([[]], { Sumac: "" }, "/D << /OFF [@Sumac] >>"))).toBeNull();
});

test("what a file lists of its layers comes with the pages that have them, without those of the pages left", async () => {
  const a = await layered(
    [["Sumac", "Hazel"], ["Tamarisk"]],
    { Sumac: "", Hazel: "", Tamarisk: "" },
    "/D << /Order [@Sumac [(Trees) @Tamarisk @Hazel]] /RBGroups [[@Sumac @Tamarisk @Hazel]] /Locked [@Tamarisk] /AS [<< /Event /Print /Category [/Print] /OCGs [@Hazel @Tamarisk] >>] >> /Configs [<< /Name (Bare) /OFF [@Sumac] >>]",
  );
  const b = await layered([["Cedar"]], { Cedar: "" }, "/D << /Order [@Cedar] /OFF [@Cedar] >>");
  expect(await layersOf(a, b)).toEqual({
    OCGs: ["Sumac", "Hazel", "Cedar"],
    D: { Order: ["Sumac", ["Trees", "Hazel"], "Cedar"], RBGroups: [["Sumac", "Hazel"]], OFF: ["Cedar"], AS: [{ Event: "Print", Category: ["Print"], OCGs: ["Hazel"] }] },
    Configs: [{ Order: ["Cedar"], OFF: ["Sumac", "Cedar"] }],
  });
});

test("a form's script names its fields by their new names, and one that may name them in another way is left and told", () => {
  const names = new Map([["Dunnage", "Dunnage 2"], ["Slip", "Slip 3"]]);
  for (const [was, now] of [
    ['AFSimple_Calculate("SUM", new Array("Dunnage", "Tare"));', 'AFSimple_Calculate("SUM", new Array("Dunnage 2", "Tare"));'],
    ["AFSimple_Calculate('PRD', 'Dunnage, Tare,Slip')", "AFSimple_Calculate('PRD', 'Dunnage 2, Tare,Slip 3')"],
    ['event.value = this.getField("Slip.Mass").value;', 'event.value = this.getField("Slip 3.Mass").value;'],
    ['this.getField("Dunnageage").value', 'this.getField("Dunnageage").value'],
  ] as const)
    expect(scriptNow(was, names)).toEqual({ js: now, sure: true });
  for (const js of ['var n = "Dunnage"; event.value = this.getField(n).value;', 'this.resetForm(["Dunnage"]);', 'AFSimple_Calculate("SUM", names);']) expect(scriptNow(js, names)).toEqual({ js, sure: false });
});

test("pages put in another order take their bookmarks and tags with them, and an order that misses one is none", async () => {
  const NAMES = ["first", "second", "third"];
  const doc = await file(NAMES.map((word, i) => ({ word, keys: `/MediaBox [0 0 ${100 + i} 200]` })), {
    catalog: "/Outlines 50 0 R /StructTreeRoot 60 0 R",
    more: [
      { num: 50, body: "<< /Type /Outlines /First 51 0 R /Last 53 0 R /Count 3 >>" },
      ...NAMES.map((name, i) => ({ num: 51 + i, body: `<< /Title (${name}) /Parent 50 0 R${i > 0 ? ` /Prev ${50 + i} 0 R` : ""}${i < 2 ? ` /Next ${52 + i} 0 R` : ""} /Dest [${10 + 2 * i} 0 R /Fit] >>` })),
      { num: 60, body: "<< /Type /StructTreeRoot /K [61 0 R 62 0 R 63 0 R] >>" },
      ...NAMES.map((name, i) => ({ num: 61 + i, body: `<< /Type /StructElem /S /Sect /T (${name}) /P 60 0 R /K [<< /Type /MCR /Pg ${10 + 2 * i} 0 R /MCID 0 >>] >>` })),
    ],
  });
  const made = await opened(reordered(doc, [0, 2, 1]) ?? new Uint8Array());
  const pages = pageTree(made);
  expect(pages.map((p) => displaySize(p).w)).toEqual([100, 102, 101]);
  expect(readOutline(made, pages).map(({ title, target }) => [title, target !== null && "page" in target ? pages.findIndex((p) => p.key === target.page) : -1])).toEqual([["first", 0], ["third", 1], ["second", 2]]);
  const tags = arrayOf(at(made, at(made, catalogOf(made), "StructTreeRoot"), "K")) ?? [];
  expect(tags.map((t) => textAt(made, t, "T"))).toEqual(["first", "third", "second"]);
  for (const order of [[0, 1], [0, 1, 1], [0, 1, 3]]) expect(reordered(doc, order)).toBeNull();
});
