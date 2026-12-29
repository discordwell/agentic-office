// The looks that a slide's own lines set or that new words take from what is round them: a background, a script that runs
// from the right, a face for each script, the deck's shown face, links on pieces, and the deck's language.
import { expect, test } from "vitest";
import { box, pngOf, type GPiece, type GRun, type GSlide } from "@agentic-office/bench/generator/pptx";
import { make } from "../index.ts";
import { content, deckOf, harbour, partsOf, textBox, title, withPart } from "../testing/deck.ts";
import { deckFolder, type DeckFolder, type SavedFolder } from "../testing/deck-folder.ts";

const made = await make({ as: "deck" });
if (!made.ok) throw new Error("no new deck");
const NEW = await deckFolder(made.file, { made: true, pictures: { "sea.png": pngOf({ w: 160, h: 90, bands: ["C55A11"] }) } });
type Lines = (lines: string[]) => string[];
const at = (words: string | RegExp, to: (line: string) => string | readonly string[]): Lines => (ls) => ls.flatMap((l) => ((typeof words === "string" ? l.includes(words) : words.test(l)) ? to(l) : [l]));
const added = (lines: readonly string[], head = "", folder = NEW, name = "New"): Promise<SavedFolder> => folder.saved({ "slides/90.md": `# slide · layout "Title and Content"${head}\ntitle: ${name}\n${lines.join("\n")}\n` });
const xmlOf = (d: DeckFolder, n = d.slides.length): string => partsOf(d.file).get(`/ppt/slides/slide${n}.xml`) ?? "";
/** The runs of a slide, each with its properties. */
const runs = (xml: string): [string, string][] => [...xml.matchAll(/<a:r><a:rPr((?:(?!<a:t>).)*)<a:t>([^<]*)/gsu)].map((m) => [m[2] ?? "", m[1] ?? ""]);

test("a slide's first line gives it a background, on which its words are in a colour that reads, and takes it off", async () => {
  const dark = await added(["content:", "  • One"], " · background 14304A");
  expect([dark.not, /<p:bg>.*?14304A/su.test(xmlOf(dark)), dark.flags(2).filter((f) => /hard to read|hardly read/u.test(f)), [...xmlOf(dark).matchAll(/<p:sp>.*?<\/p:sp>/gsu)].map((m) => m[0].includes('val="bg1"'))]).toEqual([[], true, [], [true, true, true]]);
  const off = await dark.saved({ 2: at("# ", (l) => l.replace(/ · background \S+/u, "")) });
  expect([xmlOf(off).includes("<p:bg>"), xmlOf(off).includes('val="bg1"')]).toEqual([false, false]);
  const sea = await added(["content:", "  • One"], " · background sea.png");
  expect([sea.not, xmlOf(sea)]).toEqual([[], expect.stringMatching(/<p:bg>.*?<a:blip r:embed=/su)]);
});

test("words of Hebrew run from the right in a title, a list, a table and cards, and a line typed over goes the way of its words", async () => {
  const list = await added(["content:", "  • שלום", "notes:", "  עולם"], "", NEW, "ראשון");
  expect([list.not, (xmlOf(list).match(/<a:pPr[^>]*rtl="1"/gu) ?? []).length]).toEqual([[], 2]);
  const table = await added(["content: table", "  | שם | מחיר |", "  | סירה | 120 |"]);
  expect([table.not, /<a:tblPr[^>]*rtl="1"/u.test(xmlOf(table))]).toEqual([[], true]);
  const cards = await added(["content: pieces · row · join arrow", "  - heading: ראשון", "    text: שלום", "  - heading: שני", "    text: עולם"]);
  const lines = cards.slide(2);
  const x = (words: string): number => Number(/ x ([\d.]+)/u.exec(lines[lines.findIndex((l) => l.includes(words)) - 1] ?? "")?.[1]);
  expect([cards.not, x("ראשון") > x("שני"), lines.some((l) => l.includes("points left"))]).toEqual([[], true, true]);
  const back = await list.saved({ 2: at("שלום", (l) => l.replace("שלום", "Ask at the gate")) });
  expect(/<a:pPr([^>]*)\/?>(?:(?!<a:p>).)*Ask at the gate/su.exec(xmlOf(back))?.[1] ?? "").not.toContain('rtl="1"');
});

test("new words are in the face that the slides show, and Han letters in the one that the deck's own have", async () => {
  const face = (font: string): Omit<GRun, "text"> => ({ font });
  const page = (k: number): GSlide => ({ layout: "Title and Content", pieces: [title(`Day ${k}`, face("Georgia")), content(["Pay at the quay", "渡船 at the gate"], face("Georgia"))] });
  const file = [1, 2, 3].reduce((f, k) => withPart(f, `/ppt/slides/slide${k}.xml`, (xml) => xml.replaceAll('<a:latin typeface="Georgia"/>', '<a:latin typeface="Georgia"/><a:ea typeface="Yu Mincho"/>')), deckOf([1, 2, 3].map(page)));
  const s = await added(["content:", "  • 渡船 of the club", "text box · x 1 y 6 w 4 h 0.5: 渡船"], "", await deckFolder(file));
  const looks = runs(xmlOf(s)).filter(([text]) => text.trim() !== "").map(([, look]) => [look.includes('<a:latin typeface="Georgia"'), look.includes('<a:ea typeface="Yu Mincho"')]);
  expect([s.not, looks.length > 2, looks.every(([latin]) => latin), looks.some(([, ea]) => ea)]).toEqual([[], true, true, true]);
});

test("a link is put on a whole picture or shape, on words of a cell and of the notes, and goes with its words", async () => {
  const folder = await deckFolder(harbour());
  const s = await folder.saved({
    3: at(/picture "Quay"/u, (l) => `${l} · link slide 1`),
    2: (ls) => { let first = true; return ls.map((l) => (first && /^\s*\| /u.test(l) && !l.includes("Boat") ? ((first = false), l.replace(/(\} )([^|{}]+?)( \|)/u, "$1[$2](https://example.org/x)$3")) : l)); },
    1: at("Thank the crew", (l) => l.replace("the crew", "[the crew](https://example.org/crew)")),
  });
  const rels = (n: number): string => partsOf(s.file).get(`/ppt/slides/_rels/slide${n}.xml.rels`) ?? "";
  expect([s.not, /name="Quay"[^>]*><a:hlinkClick [^>]*action="ppaction:\/\/hlinksldjump"/u.test(xmlOf(s, 3)), rels(3).includes('Target="slide1.xml"'), rels(2).includes("https://example.org/x"), [...partsOf(s.file)].some(([p, xml]) => p.includes("notesSlides/_rels") && xml.includes("https://example.org/crew"))]).toEqual([[], true, true, true, true]);
  const off = await s.saved({ 3: at(/picture "Quay"/u, (l) => l.replace(/ · link [^·]*$/u, "")) });
  expect(xmlOf(off, 3)).not.toMatch(/name="Quay"[^>]*><a:hlinkClick/u);
});

test("theme.md's line of one master changes that master's colour alone, and every slide that draws it by name goes with it", async () => {
  const s = await NEW.saved({ "theme.md": at("colours:", (l) => l.replace(/accent1 \w+/u, "accent1 8B1A4A")) });
  expect([s.not, [...partsOf(s.file)].filter(([p, xml]) => p.includes("/theme/theme1") && xml.includes("8B1A4A")).length]).toEqual([[], 1]);
  const faint = await (await added(["text box · x 1 y 6 w 4 h 0.5 · words accent1: Low"])).saved({ "theme.md": at("colours:", (l) => l.replace(/accent1 \w+/u, "accent1 F4F6F8")) });
  expect(faint.flags(2).some((f) => /hard to read|hardly read/u.test(f))).toBe(true);
});

test("a place's shape stays where text goes in, and a line's own look where its words are typed over", async () => {
  const look = { color: { rgb: "C00000" }, size: 30, bold: true } as const;
  const piece: GPiece = { kind: "shape", name: "Sign", geom: "wedgeRoundRectCallout", box: box(1, 3, 5, 1), fill: { slot: "accent2" }, body: { paras: [{ runs: [{ text: "Ask at the gate", ...look }], align: "ctr" }] } };
  const folder = await deckFolder(deckOf([{ layout: "Title Only", pieces: [title("Signs"), piece, textBox("Low", 5, "Pay here", { italic: true })] }]));
  const s = await folder.saved({ 1: (ls) => ls.map((l) => l.replace("Ask at the gate", "Pay at the quay").replace("Pay here", "Pay there")) });
  const plain = (d: DeckFolder): string => xmlOf(d).replaceAll(/<a:t>[^<]*/gu, "<a:t>").replaceAll(/ dirty="0"/gu, "");
  expect([s.not, plain(s)]).toEqual([[], plain(folder)]);
});
