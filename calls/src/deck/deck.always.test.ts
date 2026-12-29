// What holds for a deck at every change of the program: it is changed in the usual ways and everything else in it stays,
// byte for byte, and the calls keep their shape.
import { expect, test } from "vitest";
import { change, join, read } from "../index.ts";
import { deckFolder } from "../testing/deck-folder.ts";
import { commented, harbour, withParts } from "../testing/deck.ts";
import { BY, changed, differing, lineWith, reading, refusal, textsOn } from "../testing/edits.ts";

/** The harbour's plan with a comment, a part that no program but its maker knows, and one on a slide. */
const kept = (): Uint8Array =>
  withParts(commented(), [
    { part: "/customXml/item1.xml", xml: "<berths xmlns=\"urn:berths\"><berth n='4'  /></berths>", type: "application/xml", of: "/ppt/presentation.xml", rel: "customXml", id: "rIdX1" },
    { part: "/ppt/tags/tag1.xml", xml: '<p:tagLst xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tag name="KEPT" val="1"/></p:tagLst>', type: "application/vnd.openxmlformats-officedocument.presentationml.tags+xml", of: "/ppt/slides/slide3.xml", rel: "tags", id: "rIdT1" },
  ]);
const slideOf = (n: number): string => `/ppt/slides/slide${n}.xml`;

test("a deck laid out and saved with nothing changed is the same file", async () => {
  const s = await (await deckFolder(kept())).saved({});
  expect([s.did, s.not, Buffer.from(s.file).equals(kept())]).toEqual([[], [], true]);
});

test("words, a cell, a figure of a chart, a place and a note are changed in the folder, and every other part stays byte for byte", async () => {
  const f = await deckFolder(kept());
  const at = (words: string, from: string, to: string) => (ls: string[]): string[] => ls.map((l) => (l.includes(words) ? l.replace(from, to) : l));
  const s = await f.saved({
    1: (ls) => at("Thank the crew", "crew", "harbour crew")(at("Fees rise", "3%", "4%")(ls)),
    2: at("Gig", "120", "125"),
    3: (ls) => at("Counted at", "y 6.00", "y 6.20")(at('series "Boats"', "30", "31")(ls)),
  });
  expect(s.not).toEqual([]);
  expect([s.lines(1).join("\n"), s.lines(2).join("\n"), s.lines(3).join("\n")]).toEqual([expect.stringMatching(/Fees rise by 4%[\s\S]*Thank the harbour crew\./u), expect.stringMatching(/Gig \| \{\w+\} 125 \| \{\w+\} 124/u), expect.stringMatching(/y 6\.20[\s\S]*12 · 31 · 44|12 · 31 · 44[\s\S]*y 6\.20/u)]);
  expect(differing(kept(), s.file)).toEqual(["/ppt/charts/chart1.xml", "/ppt/embeddings/Microsoft_Excel_Worksheet1.xlsx", "/ppt/notesSlides/notesSlide1.xml", slideOf(1), slideOf(2), slideOf(3)]);
});

test("a slide is put in, one is moved and one is taken out, and the others' parts stay byte for byte", async () => {
  const f = await deckFolder(kept());
  const s = await f.saved({ "slides/00.md": '# slide · layout "Title and Content"\ntitle: Tides\ncontent:\n  • High at noon\n', 2: null });
  expect([s.not, (await reading(s.file)).facts.slides.map((x) => x.title)]).toEqual([[], ["Tides", "What changes", "Visitors"]]);
  const parts = differing(kept(), s.file).filter((p) => !/^\/(?:docProps\/app|\[Content_Types\]|ppt\/(?:_rels\/)?presentation)\.xml/u.test(p));
  expect(parts).toEqual(["/ppt/slides/_rels/slide2.xml.rels", "/ppt/slides/_rels/slide4.xml.rels", slideOf(2), slideOf(4)]);
});

test("the calls give what they gave: the names of an answer, of a line, of the facts and of a change, and a refusal with its code", async () => {
  const keys = (v: object | undefined): string => Object.keys(v ?? {}).sort().join(" ");
  const file = commented();
  const r = await read(file, { fits: true });
  if (!r.ok || r.format !== "deck") throw new Error("not read");
  expect([keys(r), keys(r.facts), keys(r.facts.slides[0])]).toEqual(["facts format lines ok", "author language layouts macros masters sections signed size slides themes title", "animated hidden layout line section slide slideId title transition"]);
  const LINE = "box bullet kind line part shape slide slideId text under words";
  const lines = Object.fromEntries(r.lines.filter((l) => l.chart === undefined && l.comments === undefined).map((l) => [l.kind, keys(l)]));
  expect(lines).toEqual({ slide: LINE, box: LINE, paragraph: LINE, notes: LINE, alt: LINE, chart: LINE, row: LINE.replace("bullet", "bullet cells") });
  expect([keys(r.lines.find((l) => l.chart !== undefined)?.chart), keys(r.lines.find((l) => l.comments !== undefined)?.comments?.[0])]).toEqual(["categories readOnly series source title type", "answers author date id settled text"]);
  const done = await changed(file, [{ line: (await lineWith(file, "Fees rise")).line, words: "Fees rise by 4%" }]);
  expect([keys(done), keys(done.changes[0])]).toEqual(["changes file format moved notes ok refused", "edit id kind line now oldLine oldShape oldSlide oldSlideId part shape slide slideId was"]);
  expect(keys(await join({ base: file, theirs: done.file, now: file }, BY))).toBe("changes clashes differs file format moved movedFromTheirs notes ok");
  expect(await refusal(file, [{ line: "none00", words: "x" }])).toEqual([{ edit: 0, code: "line_unknown", said: expect.any(String) as string }]);
  expect(await read(file.slice(0, 60))).toEqual({ ok: false, refused: [{ edit: null, code: "file_unreadable", said: expect.any(String) as string }] });
});

test("every kind of edit is taken in one call on a deck", async () => {
  const file = harbour();
  const { lines, facts } = await reading(file);
  const line = (words: string): string => lines.find((l) => l.text.includes(words))?.line ?? "";
  const slide = (n: number): string => facts.slides[n - 1]?.line ?? "";
  const done = await change(file, [{ line: line("Fees rise"), text: "• Fees rise by **4%**" }, { after: line("Fees rise"), text: "• The slip stays free" }, { remove: line("Winter") }, { cell: lines.find((l) => l.text.includes("Gig"))?.cells?.[1]?.cell ?? "", value: "125" }, { line: line("Counted at"), box: [72, 440, 300, 40] }, { slide: slide(2), hidden: false }, { move: slide(3), after: slide(1) }, { comment: slide(1), text: "Is this agreed?" }, { after: slide(3), text: '# slide · layout "Title Only"\ntitle: Tides' }], BY);
  if (!done.ok) throw new Error(JSON.stringify(done.refused));
  expect((await textsOn(done.file, 1)).slice(3, 6)).toEqual(["• Fees rise by **4%**", "• The slip stays free", "  ◦ For boats over 8 m"]);
  expect((await reading(done.file)).facts.slides.map((s) => s.title)).toEqual(["What changes", "Visitors", "Tides", "Fees by boat"]);
});
