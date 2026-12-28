// The language that words in a deck are marked in, by which PowerPoint spells and reads them: the one a new deck is asked for
// in, else the one its first words plainly are, and in a deck that is there that of the words round them.
import { expect, test } from "vitest";
import { change, make, read, type DeckEdit } from "../index.ts";
import { bullets, deck, para, partNames, partOf, title } from "../testing/decks.ts";

const how = { author: "Ann Lark" };
async function made(ask: { readonly language?: string } = {}): Promise<Uint8Array> {
  const r = await make({ as: "deck", ...ask });
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return r.file;
}
async function changed(file: Uint8Array, edits: readonly DeckEdit[]): Promise<Uint8Array> {
  const r = await change(file, edits, how);
  if (!r.ok) throw new Error(r.refused[0]?.said);
  return r.file;
}
/** The languages that the parts name whose names hold this. */
const named = (file: Uint8Array, parts: string): string[] => [...new Set(partNames(file).filter((p) => p.includes(parts)).flatMap((p) => [...partOf(file, p).matchAll(/ lang="([^"]*)"/gu)].map((m) => m[1] ?? "")))];
const slide = (head: string, ...points: readonly string[]): string => [`# slide · layout "Title and Content"`, `title: ${head}`, "content:", ...points.map((p) => `  • ${p}`), "notes:", `  ${points[0] ?? ""}`].join("\n");
const STEG = slide("Was sich im April ändert", "Der Steg wird zwei Wochen lang erneuert", "Die Gebühren bleiben gleich");
const SLIP = slide("What changes in April", "The slip is closed for two weeks", "The fees stay as they are");
const lineOf = async (file: Uint8Array, words: string): Promise<string> => {
  const r = await read(file, { find: words });
  return (r.ok ? r.lines[0]?.line : undefined) ?? "";
};

test("a plain deck is in the language it is asked for in, with its layouts and what comes into it later", async () => {
  const plain = await made({ language: "de-AT" });
  for (const part of ["/slideLayouts/", "/slideMasters/", "/notesMasters/"]) expect(named(plain, part)).toEqual(["de-AT"]);
  const file = await changed(plain, [{ after: null, text: SLIP }]);
  // What is asked for holds, whatever the words are.
  expect([named(file, "/slides/"), named(file, "/notesSlides/")]).toEqual([["de-AT"], ["de-AT"]]);
  const r = await read(file, { only: "facts" });
  expect(r.ok && r.format === "deck" && r.facts.language).toBe("de-AT");
  expect(named(await made({ language: "de" }), "/slideMasters/")).toEqual(["de-DE"]);
  for (const language of ["German", "de_AT"]) expect(await make({ as: "deck", language })).toMatchObject({ ok: false, refused: [{ code: "no_language" }] });
});

test("left out, the first words that are plainly of a language tell it, and the layouts stay as they are", async () => {
  const plain = await made();
  const file = await changed(plain, [{ after: null, text: STEG }]);
  expect([named(file, "/slides/"), named(file, "/notesSlides/"), named(file, "/slideLayouts/")]).toEqual([["de-DE"], ["de-DE"], ["en-US"]]);
  expect(named(await changed(plain, [{ after: null, text: SLIP }]), "/slides/")).toEqual(["en-US"]);
  // A title alone tells none: what comes after it does.
  const titled = await changed(plain, [{ after: null, text: '# slide · layout "Title Only"\ntitle: Jahresbericht' }]);
  const both = await changed(titled, [{ after: await lineOf(titled, "Jahresbericht"), text: "text box · x 1.00 y 3.00 w 4.00 h 0.50: Hafen" }]);
  expect(named(await changed(both, [{ after: null, text: STEG }]), "/notesSlides/")).toEqual(["de-DE"]);
});

test("new slides, boxes and charts in a deck that is there are marked as most of the words round them", async () => {
  const spoken = (xml: string, tag: string): string => xml.replaceAll("<a:r><a:t>", `<a:r><a:rPr lang="${tag}"/><a:t>`);
  // An empty line and a name in English first of all, as a deck that somebody wrote has them.
  const file = deck([{ id: 256, shapes: title('<a:r><a:rPr lang="en-US"/><a:t>Heron</a:t></a:r>') + spoken(bullets(...["Der Steg wird erneuert", "Die Gebühren bleiben gleich"].map((t) => para(t))), "de-CH") }]);
  const head = await lineOf(file, "# slide");
  const more = await changed(file, [
    { after: head, text: SLIP },
    { after: head, text: "text box · x 1.00 y 6.00 w 4.00 h 0.50: Fragen" },
    { after: head, text: "table · x 1.00 y 4.00 w 4.00 h 1.00\n  | Boot | Preis |\n  | Gig | 90 |" },
    { after: head, text: 'chart column · x 7.00 y 4.00 w 4.00 h 2.50\n  title: Boote\n  categories: Mai · Juni\n  series "Boote": 3 · 4' },
  ]);
  expect([named(more, "/slides/slide2"), named(more, "/notesSlides/"), named(more, "/charts/")]).toEqual([["de-CH"], ["de-CH"], ["de-CH"]]);
for (const words of ["Fragen", "Preis"]) expect(partOf(more, "/ppt/slides/slide1.xml")).toMatch(new RegExp(`<a:rPr lang="de-CH"[^>]*>(?:(?!<a:t>).)*<a:t>${words}<`, "su"));
});
