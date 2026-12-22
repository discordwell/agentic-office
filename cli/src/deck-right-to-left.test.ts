// Words typed on a slide in Hebrew or Arabic are written as PowerPoint writes them: such a title, bullet, box, cell or
// note runs from right to left from its box's right edge, checked in its own language, and a new table or row of cards of
// them has its first column or card at the right. A deck that stands keeps its directions, and one whose own such lines
// all run from the left gets its new ones as those are.
import type { DeckModel } from "@agentic-office/service/core/pml";
import type { PartName } from "@agentic-office/types";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, pieceAdded, reread } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { newDeck, partOf, slideXml } from "./testing/new-deck.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

/** What the paragraph that holds `words` says of its way: rtl, the edge it stands at and its words' language. */
function wayOf(xml: string, words: string): { rtl: boolean; at: string | undefined; lang: string | undefined } {
  const para = xml.split("<a:p>").find((p) => p.includes(words)) ?? "";
  const run = para.split("<a:r>").find((r) => r.includes(words)) ?? "";
  const pPr = /<a:pPr[^>]*>/u.exec(para)?.[0] ?? "";
  return {
    rtl: pPr.includes(' rtl="1"'),
    at: / algn="(\w+)"/u.exec(pPr)?.[1],
    lang: / lang="([\w-]+)"/u.exec(run)?.[1],
  };
}
const LEFTWARD = { rtl: true, at: "r", lang: "he-IL" };
const HEAD = '# slide · layout "Title and Content"\n';

describe("a new slide's words of Hebrew", () => {
  const slide = [
    `${HEAD}title: מה עושים בערב`,
    "- להביא מעיל.",
    "- לנעול את השער Quay 5 בשעה 18:00.",
    "- Bring a coat.",
    "notes: להזכיר את מספר הטלפון.",
  ].join("\n");

  it("run from right to left: its title, its bullets and its notes", async () => {
    const { file, saved } = await newDeck(slide);
    expect(saved).not.toContain("Not written");
    const xml = slideXml(file, 2);
    for (const words of ["מה עושים", "להביא", "לנעול"]) expect(wayOf(xml, words)).toEqual(LEFTWARD);
    expect(wayOf(partOf(file, "/ppt/notesSlides/notesSlide1.xml"), "להזכיר")).toEqual(LEFTWARD);
  });

  it("leave a line of English among them as it was, and are no fault for their edge", async () => {
    const { file, saved } = await newDeck(slide);
    expect(wayOf(slideXml(file, 2), "Bring a coat")).toMatchObject({ rtl: false, at: undefined });
    expect(saved).not.toMatch(/⚑[^\n]*right-aligned/u);
  });

  it("are a table with its first column at the right, a figure in it at its words' edge", async () => {
    const { file } = await newDeck([`${HEAD}title: ציוד`, "| פריט | כמות |", "| חבל | 12 |", "| עוגן | 3 |"].join("\n"));
    const xml = slideXml(file, 2);
    expect(/<a:tblPr[^>]*>/u.exec(xml)?.[0]).toContain(' rtl="1"');
    expect(wayOf(xml, "חבל")).toEqual(LEFTWARD);
    expect(wayOf(xml, ">12<").rtl).toBe(true);
  });
});

/** Where each piece of the slide that holds one of these words stands from the left, in EMU. */
const xOf = (xml: string, words: string): number =>
  Number(/<a:off x="(\d+)"/u.exec(xml.split("<p:sp>").find((s) => s.includes(words)) ?? "")?.[1]);

describe("new cards of Hebrew", () => {
  const cards = (arrange: string, ...all: readonly (readonly [string, string, string])[]): string =>
    [`${HEAD}title: שלושה צעדים`, `pieces · ${arrange}`, ...all.flatMap(([slot, a, b]) => [`  - ${slot}: ${a}`, "    icon: clock", `    text: ${b}`])].join("\n");

  it("are written, the first at the right, with their arrows pointing left", async () => {
    const { file, saved } = await newDeck(
      cards("row · join arrow", ["heading", "לפני", "לבדוק את החבלים."], ["heading", "בזמן", "לסגור את השער."], ["heading", "אחרי", "להתקשר למשרד."]),
    );
    expect(saved).toContain("3 pieces composed on the slide");
    const xml = slideXml(file, 2);
    expect(xOf(xml, "לפני")).toBeGreaterThan(xOf(xml, "בזמן"));
    expect(xOf(xml, "בזמן")).toBeGreaterThan(xOf(xml, "אחרי"));
    expect(xml.split("<p:cxnSp>").slice(1).map((c) => /<a:xfrm[^>]*>/u.exec(c)?.[0])).toEqual(['<a:xfrm flipH="1">', '<a:xfrm flipH="1">']);
    expect(wayOf(xml, "לבדוק")).toEqual(LEFTWARD);
  });

  it("have a figure at the edge its words stand at, and their icon at the right of them", async () => {
    const { file } = await newDeck(cards("column", ["stat", "12", "סירות ברציף"], ["stat", "85%", "מהחבלים נבדקו"]));
    const xml = slideXml(file, 2);
    expect(wayOf(xml, ">12<")).toMatchObject({ rtl: true, at: "r" });
    const icon = xml.split("<p:sp>").find((s) => s.includes("clock icon")) ?? "";
    expect(Number(/<a:off x="(\d+)"/u.exec(icon)?.[1])).toBeGreaterThan(9_000_000);
  });

  it("of English stand from the left as before", async () => {
    const { file } = await newDeck(cards("row", ["heading", "Before", "Look at the ropes."], ["heading", "After", "Ring the office."]));
    expect(xOf(slideXml(file, 2), "Look at")).toBeLessThan(xOf(slideXml(file, 2), "Ring the"));
  });
});

it("Arabic words run from right to left, checked as Arabic", async () => {
  const { file } = await newDeck(`${HEAD}title: قواعد الرصيف\n- أغلق البوابة عند السادسة.`);
  expect(wayOf(slideXml(file, 2), "قواعد")).toEqual({ rtl: true, at: "r", lang: "ar-SA" });
  expect(wayOf(slideXml(file, 2), "البوابة")).toEqual({ rtl: true, at: "r", lang: "ar-SA" });
});

/** A deck of one slide, its content these lines, opened; `ways`: what each of its paragraphs says. */
async function standing(lines: readonly string[], way = ""): Promise<string> {
  const bytes = smallDeck("Quay", [
    { layout: "Title and Content", pieces: [titleOf("Quay"), contentOf(lines), boxOf("Note 3", 6, "The office shuts at six.")] },
  ]);
  const set = (xml: string): string => xml.replaceAll(/<a:p>(?:<a:pPr[^>]*\/>)?(?=(?:(?!<\/a:p>).)*[א-ת])/gsu, `<a:p><a:pPr ${way}/>`);
  const slides = (d: DeckModel): PartName[] => d.slides.map((s) => s.part);
  const file = written("Quay.pptx", way === "" ? bytes : partsRewritten(bytes, slides, set));
  expect((await ao("open", file)).exit).toBe(0);
  return file;
}
const first = "/ppt/slides/slide1.xml";

describe("on a slide that stands", () => {
  it("a line typed over in Hebrew runs from right to left, and the others stay as they are", async () => {
    const file = await standing(["Bring a coat.", "Shut the gate."]);
    const before = deckPart(file, first).split("<a:p>").find((p) => p.includes("Shut the gate"));
    edit(file, 1, /Bring a coat/u, (l) => l.replace("Bring a coat.", "נא להביא מעיל."));
    edit(file, 1, /The office shuts/u, (l) => l.replace("The office shuts at six.", "המשרד נסגר בשש."));
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    const xml = deckPart(file, first);
    expect(wayOf(xml, "להביא")).toMatchObject({ rtl: true, at: "r" });
    expect(wayOf(xml, "המשרד")).toMatchObject({ rtl: true, at: "r" });
    expect(xml.split("<a:p>").find((p) => p.includes("Shut the gate"))).toBe(before);
  });

  it("a centred line stays centred", async () => {
    const file = await standing(["Bring a coat.", "Shut the gate."]);
    edit(file, 1, /The office shuts/u, () => "text box · x 1.00 y 6.00 w 7.00 h 0.60 · centered: המשרד נסגר בשש.");
    const { text } = await ao("save", file);
    expect(wayOf(deckPart(file, first), "המשרד"), text).toMatchObject({ rtl: true, at: "ctr" });
  });

  it("Hebrew that runs from the left keeps its way, and a new line is as those are", async () => {
    const file = await standing(["השער נסגר בשש.", "נא להביא מעיל."]);
    const before = deckPart(file, first).split("<a:p>").find((p) => p.includes("נסגר"));
    pieceAdded(file, 1, "text box · x 1.00 y 4.00 w 7.00 h 0.60: המשרד סגור.");
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    const xml = deckPart(file, first);
    expect(xml.split("<a:p>").find((p) => p.includes("נסגר"))).toBe(before);
    expect(wayOf(xml, "המשרד").rtl).toBe(false);
  });

  it("a title and a table of Hebrew typed over in English run from the left, and back with their words", async () => {
    const { file } = await newDeck([`${HEAD}title: ציוד`, "| פריט | כמות |", "| חבל | 12 |"].join("\n"));
    const made = slideXml(file, 2);
    const PAIRS = [["ציוד", "Gear"], ["פריט", "Item"], ["כמות", "Count"], ["חבל", "Rope"]] as const;
    const typed = async (from: 0 | 1): Promise<string> => {
      for (const pair of PAIRS) edit(file, 2, new RegExp(pair[from], "u"), (l) => l.replace(pair[from], pair[from === 0 ? 1 : 0]));
      const { exit, text } = await ao("save", file);
      expect(exit, text).toBe(0);
      return slideXml(file, 2);
    };
    const xml = await typed(0);
    expect(/<a:tblPr[^>]*>/u.exec(xml)?.[0]).not.toContain("rtl");
    for (const words of ["Gear", "Item", "Rope"]) expect(wayOf(xml, words), words).toEqual({ rtl: false, at: undefined, lang: "en-US" });
    expect(wayOf(xml, "Count")).toMatchObject({ rtl: false, at: "r" });
    expect(await typed(1)).toBe(made);
  });

  it("Hebrew that runs from the right gets a new line that does", async () => {
    const file = await standing(["השער נסגר בשש.", "נא להביא מעיל."], 'algn="r" rtl="1"');
    pieceAdded(file, 1, "text box · x 1.00 y 4.00 w 7.00 h 0.60: המשרד סגור.");
    const { exit, text } = await ao("save", file);
    expect(exit, text).toBe(0);
    expect(wayOf(deckPart(file, first), "המשרד")).toMatchObject({ rtl: true, at: "r" });
    expect(await reread(file, 1)).toContain("המשרד סגור.");
  });
});
