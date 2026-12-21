// The layers of several files as one configuration, through the page writer's entry: each group keeps the state its own
// file gives it, by that file's base state, lists, intents and open action; only the groups the kept pages hold are
// listed, in the files' own order of nesting, with their automatic states.
import { expect, test } from "vitest";
import type { FileId } from "@agentic-office/types";
import { arrayOf, dictOf, openObjects, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { buildPdf, streamBody } from "../objects/testing/build.ts";
import { at, catalogOf, resolve, textAt } from "../read/values.ts";
import { writePages } from "./index.ts";

/** A file of one page a list of group names; group k of `groups` is object 20 + k, its `more` keys with it. */
async function layered(
  pages: readonly (readonly string[])[],
  groups: Readonly<Record<string, string>>,
  config: string,
  catalog = "",
): Promise<ObjectDoc> {
  const names = Object.keys(groups);
  const num = (name: string): number => 20 + names.indexOf(name);
  const refs = (text: string): string => text.replace(/@(\w+)/gu, (_, n: string) => `${String(num(n))} 0 R`);
  const objects = [
    {
      num: 1,
      body: refs(
        `<< /Type /Catalog /Pages 2 0 R /OCProperties << /OCGs [${names.map((n) => `@${n}`).join(" ")}] ${config} >> ${catalog} >>`,
      ),
    },
    {
      num: 2,
      body: `<< /Type /Pages /Kids [${pages.map((_, k) => `${String(3 + k)} 0 R`).join(" ")}] /Count ${String(pages.length)} /MediaBox [0 0 300 300] >>`,
    },
    ...pages.map((held, k) => ({
      num: 3 + k,
      body: refs(
        `<< /Type /Page /Parent 2 0 R /Contents 19 0 R /Resources << /Properties << ${held.map((n) => `/${n} @${n}`).join(" ")} >> >> >>`,
      ),
    })),
    { num: 19, body: streamBody("", "") },
    ...names.map((n) => ({ num: num(n), body: `<< /Type /OCG /Name (${n}) ${groups[n] ?? ""} >>` })),
  ];
  const r = await openObjects(buildPdf(objects, "/Root 1 0 R"));
  if (!r.ok) throw new Error(JSON.stringify(r.refusal));
  return r.doc;
}

/** The first page of each file as one new file's /OCProperties, every group by its name. */
async function joined(...docs: readonly ObjectDoc[]): Promise<unknown> {
  const attached = new Map(docs.map((doc, i) => [`f${String(i)}` as FileId, { name: `f${String(i)}.pdf`, doc }]));
  const pages = [...attached.keys()].map((file) => ({ file, page: 1, turn: 0 as const }));
  const written = writePages({ own: null, attached, pages });
  if (!written.ok) throw new Error(written.refusal.why);
  const opened = await openObjects(written.bytes);
  if (!opened.ok) throw new Error(opened.refusal.reason);
  const { doc } = opened;
  const plain = (v: PdfValue): unknown => {
    const ref = refOf(v);
    const name = ref === null ? null : textAt(doc, v, "Name");
    if (name !== null) return name;
    const r = resolve(doc, v);
    if (r?.t === "str") return `"${String.fromCharCode(...r.v)}"`;
    const items = arrayOf(r);
    if (items !== null) return items.map(plain);
    const keys = dictOf(r);
    return keys === null ? r?.v : Object.fromEntries([...keys].map(([k, x]) => [k, plain(x)]));
  };
  const props = at(doc, catalogOf(doc), "OCProperties");
  return props === null ? null : plain(props);
}

test("each group is off or on as its own file has it, whatever its base state", async () => {
  const a = await layered([["Sumac", "Birch"]], { Sumac: "", Birch: "" }, "/D << /OFF [@Birch] >>");
  const b = await layered([["Cedar", "Elder"]], { Cedar: "", Elder: "" }, "/D << /BaseState /OFF /ON [@Elder] >>");
  expect(await joined(a, b)).toEqual({
    OCGs: ["Sumac", "Birch", "Cedar", "Elder"],
    D: { OFF: ["Birch", "Cedar"] },
  });
});

test("the list of layers, sets, locks and automatic states follow file by file, without the groups of pages left", async () => {
  const a = await layered(
    [["Sumac", "Birch", "Hazel"], ["Tamarisk"]],
    { Sumac: "", Birch: "", Hazel: "/Usage << /Print << /PrintState /OFF >> >>", Tamarisk: "" },
    `/D << /Order [@Sumac @Tamarisk [@Birch] [(Trees) @Tamarisk @Hazel]] /RBGroups [[@Sumac @Tamarisk @Birch]] /Locked [@Tamarisk]
      /AS [<< /Event /Print /Category [/Print] /OCGs [@Hazel @Tamarisk] >> << /Event /View /Category [/View] /OCGs [@Tamarisk] >>] >>`,
  );
  const b = await layered([["Cedar"]], { Cedar: "" }, "/D << /Order [@Cedar] /Locked [@Cedar] >>");
  expect(await joined(a, b)).toEqual({
    OCGs: ["Sumac", "Birch", "Hazel", "Cedar"],
    D: {
      Order: ["Sumac", "Birch", ['"Trees"', "Hazel"], "Cedar"],
      RBGroups: [["Sumac", "Birch"]],
      Locked: ["Cedar"],
      AS: [{ Event: "Print", Category: ["Print"], OCGs: ["Hazel"] }],
    },
  });
});

test("a layer an open action switches off is off, as the new file does not run the action", async () => {
  const a = await layered(
    [["Sumac", "Birch"]],
    { Sumac: "", Birch: "" },
    "/D << >>",
    "/OpenAction << /S /SetOCGState /State [/OFF @Birch] >>",
  );
  expect(await joined(a)).toEqual({ OCGs: ["Sumac", "Birch"], D: { OFF: ["Birch"] } });
});

test("a group its file's configuration has no say over is not switched off by another file's", async () => {
  const a = await layered([["Sumac"]], { Sumac: "/Intent /Design" }, "/D << /OFF [@Sumac] >>");
  const b = await layered(
    [["Cedar"]],
    { Cedar: "/Intent /Design" },
    "/D << /Intent [/View /Design] /OFF [@Cedar] >>",
  );
  expect(await joined(a, b)).toEqual({
    OCGs: ["Sumac", "Cedar"],
    D: { Intent: ["View", "Design"], OFF: ["Cedar"] },
  });
});

test("a second configuration keeps its states, with the other file's groups as that file opens", async () => {
  const a = await layered(
    [["Sumac", "Birch"]],
    { Sumac: "", Birch: "" },
    "/D << /OFF [@Birch] >> /Configs [<< /Name (Bare) /OFF [@Sumac @Birch] >>]",
  );
  const b = await layered([["Cedar"]], { Cedar: "" }, "/D << /OFF [@Cedar] >>");
  expect(await joined(a, b)).toEqual({
    OCGs: ["Sumac", "Birch", "Cedar"],
    D: { OFF: ["Birch", "Cedar"] },
    Configs: [{ OFF: ["Sumac", "Birch", "Cedar"] }],
  });
});

test("files with no layers make a file with none", async () => {
  const a = await layered([[]], { Sumac: "" }, "/D << /OFF [@Sumac] >>");
  expect(await joined(a)).toBeNull();
});
