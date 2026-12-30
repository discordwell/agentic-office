// Files with macros, templates and shows: a change leaves their kind and their macros byte for byte, and says of a
// workbook's what they do not follow.
import { DEFAULT_LIMITS, mainDocumentPart, openPackage, packageParts, partBytes, PartPlan, savePackage } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import { expect, test } from "vitest";
import { change, make, read } from "./index.ts";
import { book } from "./testing/books.ts";
import { harbour } from "./testing/deck.ts";
import { each } from "./testing/each.ts";
import { HEADING, para, run, word } from "./testing/word.ts";
import type { Changed, Edit, Reading } from "./types.ts";

const by = { author: "Ann Teal", tracked: false };
const OFFICE = "application/vnd.openxmlformats-officedocument.";
const RELATED = "http://schemas.microsoft.com/office/2006/relationships";
/** Bytes that a program which wrote them anew would not write so. */
const PROJECT = Uint8Array.from({ length: 600 }, (_, i) => (i * 31) % 256);
const SIGNATURE = Uint8Array.from({ length: 90 }, (_, i) => (i * 17) % 256);

const opened = (file: Uint8Array) => {
  const r = openPackage(file, DEFAULT_LIMITS, ["wordprocessing", "spreadsheet", "presentation"]);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
};
const built = (plan: PartPlan): Uint8Array => {
  const r = plan.build();
  if (!r.ok) throw new Error(r.refusal.detail);
  return savePackage(r.doc);
};
/** The file as one of another kind, by its main part's type, with macros that somebody signed. */
function as(file: Uint8Array, type: string, macros: boolean): Uint8Array {
  const doc = opened(file);
  const main = mainDocumentPart(doc);
  const plan = new PartPlan(doc);
  plan.reshape("/[Content_Types].xml" as PartName, (xml) => xml.replace(/(?<=ContentType=")[^"]*\.main\+xml/u, type));
  if (macros) {
    const at = (name: string): PartName => main.replace(/[^/]+$/u, name) as PartName;
    plan.copy(at("vbaProject.bin"), PROJECT, "application/vnd.ms-office.vbaProject");
    plan.copy(at("vbaProjectSignature.bin"), SIGNATURE, "application/vnd.ms-office.vbaProjectSignature");
    plan.relate(main, `${RELATED}/vbaProject`, { part: at("vbaProject.bin") } as never);
    plan.relate(at("vbaProject.bin"), `${RELATED}/vbaProjectSignature`, { part: at("vbaProjectSignature.bin") } as never);
  }
  return built(plan);
}
/** Each part's bytes by its name. */
const partsOf = (file: Uint8Array): Map<string, string> => {
  const doc = opened(file);
  return new Map(packageParts(doc).map(({ name }) => { const r = partBytes(doc, name); return [name as string, r?.ok === true ? Buffer.from(r.bytes).toString("base64") : ""] as const; }));
};
const done = async (file: Uint8Array, edits: readonly Edit[]): Promise<Changed> => {
  const r = await change(file, edits, by);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  return r;
};

const rules = word(para(run("Loft rules"), { props: HEADING }) + para(run("The loft is swept weekly.")));
const hires = book({ Hires: [["Boat", "Fee"], ["Gig", 27], ["Skiff", 30]], Dues: [["Boat", "Due"], ["Gig", 4]] });
const swept = (r: Reading): Edit => ({ line: r.lines[1]?.line ?? "", text: "The loft is swept daily." });
const fee = (): Edit => ({ cell: "Hires!B2", value: 31 });
const stays = (r: Reading): Edit => ({ line: r.lines.find((l) => l.text.includes("What changes"))?.line ?? "", words: "What stays" });

const KINDS: readonly (readonly [string, Uint8Array, readonly [type: string, macros: boolean], (r: Reading) => Edit, touched: string])[] = [
  [".docm", rules, ["application/vnd.ms-word.document.macroEnabled.main+xml", true], swept, "/word/document.xml"],
  [".dotx", rules, [`${OFFICE}wordprocessingml.template.main+xml`, false], swept, "/word/document.xml"],
  [".dotm", rules, ["application/vnd.ms-word.template.macroEnabledTemplate.main+xml", true], swept, "/word/document.xml"],
  [".xlsm", hires, ["application/vnd.ms-excel.sheet.macroEnabled.main+xml", true], fee, "/xl/worksheets/sheet1.xml"],
  [".xltx", hires, [`${OFFICE}spreadsheetml.template.main+xml`, false], fee, "/xl/worksheets/sheet1.xml"],
  [".xltm", hires, ["application/vnd.ms-excel.template.macroEnabled.main+xml", true], fee, "/xl/worksheets/sheet1.xml"],
  [".pptm", harbour(), ["application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml", true], stays, "/ppt/slides/slide1.xml"],
  [".potx", harbour(), [`${OFFICE}presentationml.template.main+xml`, false], stays, "/ppt/slides/slide1.xml"],
  [".ppsx", harbour(), [`${OFFICE}presentationml.slideshow.main+xml`, false], stays, "/ppt/slides/slide1.xml"],
];
test("a file with macros, a template and a show each stay one, with the macros as they were", () => each(KINDS, async (_, plain, [type, macros], edit, touched) => {
  const file = as(plain, type, macros);
  const r = await read(file);
  if (!r.ok) throw new Error(JSON.stringify(r.refused));
  expect(r.format === "pdf" ? null : r.facts.macros).toBe(macros);
  const made = await done(file, [edit(r)]);
  expect(made.notes).toEqual([]);
  const [was, now] = [partsOf(file), partsOf(made.file)];
  expect([...now.keys()].sort()).toEqual([...was.keys()].sort());
  // The titles of a deck's slides stand in its properties too.
  expect([...now].flatMap(([name, bytes]) => (was.get(name) === bytes || name === "/docProps/app.xml" ? [] : [name]))).toEqual([touched]);
}));

test("a note says what a workbook's macros do not follow, and when the signature over them goes", async () => {
  const file = as(hires, "application/vnd.ms-excel.sheet.macroEnabled.main+xml", true);
  const codes = async (of: Uint8Array, edits: readonly Edit[]): Promise<unknown[]> => (await done(of, edits)).notes.map((n) => [n.code, /"\w+"/u.exec(n.said)?.[0]]);
  expect(await codes(file, [{ renameSheet: "Dues", to: "Owed" }])).toEqual([["macros_stay", '"Dues"']]);
  expect(await codes(file, [{ remove: "Hires!2:2" }])).toEqual([["macros_stay", '"Hires"']]);
  expect(await codes(file, [{ addSheet: "Berths" }])).toEqual([["macros_signed", undefined]]);
  expect(await codes(file, [{ remove: "Dues" }])).toEqual([["macros_stay", '"Dues"'], ["macros_signed", undefined]]);
  expect(await codes(hires, [{ remove: "Dues" }, { remove: "Hires!2:2" }])).toEqual([]);
});

test("a Word file made in the look of a template with macros is a plain document", async () => {
  const like = as(rules, "application/vnd.ms-word.template.macroEnabledTemplate.main+xml", true);
  const r = await make({ as: "word", like, text: "# Notice" });
  if (!r.ok) throw new Error(JSON.stringify(r));
  const types = Buffer.from(partsOf(r.file).get("/[Content_Types].xml") ?? "", "base64").toString("utf8");
  expect(types).toContain(`${OFFICE}wordprocessingml.document.main+xml`);
  expect(types).not.toMatch(/macro|template/iu);
  expect([...partsOf(r.file).keys()].filter((n) => n.includes("vba"))).toEqual([]);
});
