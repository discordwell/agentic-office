// A new deck: its look line, and one made in another deck's look, which has that deck's masters, layouts and theme, a kind
// of slide for what was drawn on its slides by hand, and none of its words.
import { expect, test } from "vitest";
import { box, pngOf, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { pptxLike, type MadeLikeDeck } from "@agentic-office/service/core";
import type { LayoutModel } from "@agentic-office/service/core/pml";
import { make } from "../index.ts";
import { bytesOf, content, deckOf, partsOf, textBox, title, withPart } from "../testing/deck.ts";
import { deckFolder, type DeckFolder } from "../testing/deck-folder.ts";

const made = await make({ as: "deck" });
if (!made.ok) throw new Error("no new deck");
const NEW = await deckFolder(made.file, { made: true });
type Lines = (lines: string[]) => string[];
const at = (words: string, to: (line: string) => string | readonly string[]): Lines => (ls) => ls.flatMap((l) => (l.includes(words) ? to(l) : [l]));
const look = (words: string): Promise<Awaited<ReturnType<DeckFolder["saved"]>>> => NEW.saved({ "deck.md": (ls) => ls.map((l) => (l.startsWith("look:") ? `look: ${words}` : l)) });
const theme = (d: DeckFolder): string => d.lines("theme.md").slice(2, 4).join("\n");

const like = (file: Uint8Array): MadeLikeDeck => {
  const r = pptxLike(file);
  if ("reason" in r) throw new Error(r.reason);
  return r;
};
const page = (name: string, ...more: readonly GPiece[]): GSlide => ({ layout: "Title and Content", pieces: [title(name), content(["Post the form", "Wait a week"]), ...more] });
const head = (name: string, ...more: readonly GPiece[]): GSlide => ({ layout: "Title Only", pieces: [title(name), ...more] });
const label = (name: string, x: number, y: number, w: number, text: string, geom = "rect"): GPiece => ({ kind: "shape", name, geom, box: box(x, y, w, 0.7), fill: { rgb: "DCE6EE" }, body: { paras: [{ runs: [{ text, size: 14 }] }] } });
const layouts = (m: MadeLikeDeck): LayoutModel[] => m.now.masters.flatMap((x) => x.layouts);
const holds = (file: Uint8Array, word: string): string[] => [...partsOf(file)].flatMap(([p, xml]) => (xml.includes(word) ? [p] : []));

test("a new deck's look is what its line names: colours, a picture for its cover and faces", async () => {
  const s = await look("teal and coral · rings · Georgia and Arial");
  expect([s.not, /heading font Georgia.*body font Arial/su.test(theme(s)), /accent1 1F5C8A/u.test(theme(NEW)), /accent1 1F5C8A/u.test(theme(s))]).toEqual([[], true, true, false]);
  const cover = (d: DeckFolder): string => [...partsOf(d.file)].find(([p, xml]) => p.includes("slideLayouts/") && xml.includes('name="Title Slide"'))?.[1] ?? "";
  expect(cover(s) === cover(NEW)).toBe(false);
  const own = await look("1F4E79 and C55A11 · dots · Arial");
  expect([own.not, /accent1 1F4E79 · accent2 C55A11/u.test(theme(own))]).toEqual([[], true]);
  const no = await look("wibble and coral · rings · Arial");
  expect([no.same(NEW), no.not.length]).toEqual([true, 1]);
});

test("every look a new deck offers has words that read on each kind of its slides", async () => {
  const looks = NEW.lines("deck.md").flatMap((l) => /^- .*: (\w+ and \w+ · \w+ · .*)$/u.exec(l)?.[1] ?? []);
  expect(looks.length).toBeGreaterThan(8);
  const slides = Object.fromEntries(["Title and Content", "Section Header", "Closing"].map((name, k) => [`slides/9${k}.md`, `# slide · layout "${name}"\ntitle: Night boats\ncontent:\n  Ask at the gate\n`]));
  for (const words of looks) {
    const s = await (await look(words)).saved(slides);
    expect([words, [1, 2, 3, 4].flatMap((n) => s.flags(n)).filter((f) => /hard to read|hardly read/u.test(f))]).toEqual([words, []]);
  }
});

const OLD = deckOf(
  [
    { layout: "Title Slide", pieces: [title("Pelican ferries")], notes: ["Thank the pilots"] },
    page("Winter timetable"),
    { layout: "Title Only", pieces: [title("Foghorn log"), { kind: "chart", name: "Chart 4", box: box(1, 2, 8, 4), chart: 0 }, { kind: "picture", name: "Quay", alt: "Bolsover pier", box: box(10, 2, 2, 2), media: 0 }] },
  ],
  { charts: [{ title: "Lost to fog", categories: ["Bolsover pier"], series: [{ name: "Crossings", values: [4] }] }], media: [{ w: 40, h: 40, bands: ["C55A11"] }], sections: [{ name: "Opening chapter", slides: [0, 1, 2] }] },
);
test("a deck in another's look keeps its masters, layouts and theme as they are, and none of its words", () => {
  const m = like(OLD);
  for (const word of ["Pelican ferries", "Winter timetable", "Thank the pilots", "Foghorn log", "Bolsover pier", "Crossings", "Opening chapter", "Harbour plan"]) expect([word, holds(OLD, word).length > 0, holds(m.bytes, word)]).toEqual([word, true, []]);
  const kept = [...partsOf(OLD)].filter(([p]) => /\/theme\/theme1|slideLayouts\/slideLayout\d+\.xml$|tableStyles/u.test(p));
  expect([kept.length > 6, kept.filter(([p, xml]) => partsOf(m.bytes).get(p) !== xml).map(([p]) => p)]).toEqual([true, []]);
  expect([m.now.slides.length, m.now.size, [...partsOf(m.bytes).keys()].filter((p) => /\/(?:slides|notesSlides|charts|embeddings|media)\/|docProps/u.test(p))]).toEqual([0, m.was.size, []]);
  // What is no deck gives none.
  expect("reason" in pptxLike(OLD.slice(0, 900))).toBe(true);
});

test("what stood on the other deck's slides by hand is a kind of slide of the new one, a band drawn and a diagram's room a place", () => {
  const band: GPiece = { kind: "shape", name: "Band", geom: "rect", box: box(0, 7.1, 13.333, 0.4), fill: { rgb: "C55A11" } };
  const steps = head("How a claim is settled", label("Post", 1, 2.4, 1.6, "Post room"), label("Desk", 3.9, 2.2, 1.9, "Claims desk"), label("Adviser", 3.4, 4.6, 2.4, "Medical adviser"), label("Till", 8.2, 3.1, 1.3, "Paid"), label("Appeal", 7.4, 5.2, 2, "Appeal"), { kind: "connector", name: "To desk", from: "Post", to: "Desk", box: box(2.6, 2.6, 1.3, 0) });
  const claims = layouts(like(deckOf([page("What we pay"), page("Who asks"), steps, page("What it costs")]))).find((l) => l.name === "Title and diagram");
  expect([claims?.shapes.length, claims?.placeholders.map((p) => p.type).filter((t) => t === "title" || t === "obj" || t === "body")]).toEqual([0, ["title", "obj"]]);
  const banded = layouts(like(deckOf([page("One", band), page("Two", band), page("Three", band)]))).filter((l) => l.shapes.some((s) => s.name === "Band"));
  expect(banded).toHaveLength(1);
  const photo = (n: number): GPiece => ({ kind: "picture", name: "Quay", alt: "The quay", box: box(8, 2, 4.4, 4.4), media: n });
  const m = like(deckOf([page("One"), head("Two", photo(0), textBox("Said", 3, "Ask at the gate")), head("Three", photo(1), textBox("Said", 3, "Pay at the quay")), page("Four")], { media: ["7A8B99", "C9D3DA"].map((c) => ({ w: 90, h: 90, bands: [c] })) }));
  expect([layouts(m).some((l) => l.placeholders.some((p) => p.type === "pic")), [...partsOf(m.bytes).keys()].filter((p) => p.includes("/media/"))]).toEqual([true, []]);
});

/** A deck whose slides show cards of its own: a rust outline, square corners. */
const card = (name: string, x: number): GPiece => ({ kind: "shape", name, geom: "rect", box: box(x, 2.2, 3.4, 3), fill: { rgb: "FDF1E8" }, line: { rgb: "C55A11" }, body: { paras: [{ runs: [{ text: name, size: 20, bold: true, color: { rgb: "7A2E10" } }] }, { runs: [{ text: "Tied to the quay by noon", size: 14, color: { rgb: "7A2E10" } }] }], anchor: "t" } });
test("new cards in the other deck's look are that deck's own card, with the words typed", async () => {
  const m = like(deckOf([page("One"), head("Boats", card("Gig", 1), card("Yawl", 4.9), card("Skiff", 8.8)), head("Crews", card("Ann", 1), card("Bob", 4.9), card("Cat", 8.8)), page("Four")]));
  const folder = await deckFolder(m.bytes, { like: m.forms.source, made: true });
  const s = await folder.saved({ "slides/01.md": '# slide · layout "Title and cards"\ntitle: Jobs\ncontent: pieces · row\n  - heading: Wash\n    text: Jars washed\n  - heading: Fill\n    text: Jars filled\n  - heading: Seal\n    text: Jars sealed\n' });
  const xml = partsOf(s.file).get("/ppt/slides/slide1.xml") ?? "";
  expect([s.not, [...xml.matchAll(/<a:off x="(\d+)" y="2011680"\/>(?:(?!<\/p:spPr>).)*C55A11/gsu)].map(([, x]) => Number(x) / 914_400), /Gig|Yawl|Ann|Tied/u.test(xml), [...xml.matchAll(/<a:t>([^<]*)/gu)].map((t) => t[1])]).toEqual([[], [1, 4.9, 8.8], false, ["Jobs", "Wash", "Jars washed", "Fill", "Jars filled", "Seal", "Jars sealed"]]);
});

test("a deck made of a template is a deck, and a layout takes a name that no other has", () => {
  const type = (kind: string): string => `application/vnd.openxmlformats-officedocument.presentationml.${kind}.main+xml`;
  const template = withPart(OLD, "/[Content_Types].xml", (xml) => xml.replace(type("presentation"), type("template")));
  expect(partsOf(like(template).bytes).get("/[Content_Types].xml")).toContain(type("presentation"));
  const words = (name: string, y: number, size: number, text: string): GPiece => ({ kind: "shape", name, textBox: true, box: box(1, y, 9, 1.2), body: { paras: [{ runs: [{ text, size, bold: true }] }] } });
  const cover: GSlide = { layout: "Blank", pieces: [{ kind: "shape", name: "Band", geom: "rect", box: box(0, 0, 13.333, 2), fill: { rgb: "7A2E3A" } }, words("Head", 2.6, 44, "The boathouse in spring"), words("Under", 4.2, 20, "Oars, ropes and paint")] };
  const names = layouts(like(deckOf([cover, page("What we have"), page("What we lack"), page("What it costs")]))).map((l) => l.name.toLowerCase());
  expect([names.length, new Set(names).size]).toEqual([names.length, names.length]);
  expect(names).toEqual(expect.arrayContaining(["title slide", "title slide 2"]));
});

test("a picture of the other deck's master stays in the look", async () => {
  const logo = pngOf({ w: 30, h: 30, bands: ["1F4E79"] });
  const flagged = await (await deckFolder(OLD, { pictures: { "logo.png": logo } })).saved({ "master.md": (ls) => { const k = ls.findIndex((l) => l.startsWith("## ")); return [...ls.slice(0, k), "picture · x 12 y 0.2 w 1 h 1: logo.png", "  alt: The club's flag", "", ...ls.slice(k)]; } });
  const m = like(flagged.file);
  const kept = [...partsOf(m.bytes).keys()].filter((p) => p.includes("/media/"));
  expect(kept.map((p) => Buffer.from(bytesOf(m.bytes, p)).equals(logo))).toEqual([true]);
});
