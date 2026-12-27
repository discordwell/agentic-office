// ao check on what a deck does while it is shown and what a new slide or box does not take part in: slides that go on by
// themselves, a custom show that holds every slide, boxes and lines that come in one by one; and a copy of a hidden slide.
import type { GSlide } from "@agentic-office/bench/generator/pptx";
import { afterEach, expect, it } from "vitest";
import { runAo } from "./cli.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const WORDS = ["Boats", "Oars", "Ropes", "Sails"];
const slide = (word: string, ...more: GSlide["pieces"]): GSlide => ({ layout: "Title Only", pieces: [titleOf(word), boxOf("Note", 3, `What the ${word.toLowerCase()} cost`), ...more] });
type Edit = (xml: string) => string;
/** A deck of these slides, those at `at` rewritten by `edit`, and the deck's own part by `own`, which gets the slides' relationship ids. */
function deck(slides: readonly GSlide[], at: readonly number[] = [], edit: Edit = (xml) => xml, own?: (xml: string, rels: readonly string[]) => string): string {
  const bytes = smallDeck("Club day", slides);
  const first = at.length === 0 ? bytes : partsRewritten(bytes, (d) => d.slides.filter((_, k) => at.includes(k)).map((s) => s.part), edit);
  let rels: readonly string[] = [];
  const all = own === undefined ? first : partsRewritten(first, (d) => { rels = d.slides.map((s) => s.rel); return [d.part]; }, (xml) => own(xml, rels));
  return written("Club day.pptx", all);
}
async function told(now: string, old: string): Promise<string[]> {
  const { text } = await runAo(["check", now, "--against", old], { PATH: "" });
  return text.split("\n").filter((l) => /goes on by itself|custom shows? |one by one|this new slide is hidden/u.test(l));
}

it("names a new slide that waits for a click in a deck that goes on by itself", async () => {
  const runs = (attributes = 'advClick="0" advTm="8000"'): Edit => (xml) => xml.replace(/<\/p:clrMapOvr>/u, `</p:clrMapOvr><p:transition ${attributes}/>`);
  const slides = WORDS.map((w) => slide(w));
  const more = [...slides.slice(0, 2), slide("Paint"), ...slides.slice(2)];
  expect(await told(deck(more, [0, 1, 3, 4], runs()), deck(slides, [0, 1, 2, 3], runs()))).toEqual([
    '- slide 3: every other slide goes on by itself, after 8 s, and this new one stays until somebody clicks. Give it the time that the others have (<p:transition advClick="0" advTm="8000"/> right after <p:clrMapOvr>).',
  ]);
  expect(await told(deck(more, [0, 1, 2, 3, 4], runs()), deck(slides, [0, 1, 2, 3], runs()))).toEqual([]);
  // A deck that is run by hand, whatever else its slides change with.
  expect(await told(deck(more, [0, 1, 3, 4], runs('spd="slow"')), deck(slides, [0, 1, 2, 3], runs('spd="slow"')))).toEqual([]);
});

it("names a new slide that a custom show of all the others does not hold, and none beside a show of some", async () => {
  const show = (out: readonly number[]) => (xml: string, rels: readonly string[]): string =>
    xml.replace(/(<p:notesSz [^>]*\/>)/u, `$1<p:custShowLst><p:custShow name="For members" id="0"><p:sldLst>${rels.filter((_, k) => !out.includes(k)).map((r) => `<p:sld r:id="${r}"/>`).join("")}</p:sldLst></p:custShow></p:custShowLst>`);
  const slides = WORDS.map((w) => slide(w));
  const more = [...slides.slice(0, 2), slide("Paint"), slide("Tar"), ...slides.slice(2)];
  const shows = (all: readonly GSlide[], ...out: readonly number[]): string => deck(all, [], undefined, show(out));
  expect(await told(shows(more, 2, 3), shows(slides))).toEqual([
    '- slides 3 and 4: the custom show "For members" holds every other slide and not these new ones. Put them into that show too, or say in your reply that they are not in it.',
  ]);
  expect(await told(shows(more), shows(slides))).toEqual([]);
  expect(await told(shows(more, 0, 2, 3), shows(slides, 0))).toEqual([]);
});

/** The slide with an effect on a click for each of these targets, brought in one after another. */
const coming = (targets: (xml: string) => readonly string[]): Edit => (xml) => {
  const each = targets(xml).map((t, k) => {
    const n = 3 + k * 4;
    const set = `<p:set><p:cBhvr><p:cTn id="${n + 3}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl>${t}</p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>`;
    const effect = `<p:par><p:cTn id="${n + 2}" presetID="1" presetClass="entr" presetSubtype="0" fill="hold" nodeType="clickEffect"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${set}</p:childTnLst></p:cTn></p:par>`;
    return `<p:par><p:cTn id="${n}" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="${n + 1}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>${effect}</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`;
  });
  const sequence = `<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>${each.join("")}</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`;
  return xml.replace(/<\/p:clrMapOvr>/u, `</p:clrMapOvr><p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>${sequence}</p:childTnLst></p:cTn></p:par></p:tnLst></p:timing>`);
};
/** The number of the shape of this name. */
const shapeIn = (xml: string, name: string): string => new RegExp(`<p:cNvPr id="(\\d+)" name="${name}"`, "u").exec(xml)?.[1] ?? "0";

it("names a new box, and a new line of a list, that stand there from the start where the others come in one by one", async () => {
  const boxes = (...names: readonly string[]): GSlide => ({ layout: "Title Only", pieces: [titleOf("What it costs"), ...names.map((n, k) => boxOf(n, 2 + k, `The ${n.toLowerCase()}`))] });
  const by = (...names: readonly string[]): Edit => coming((xml) => names.map((n) => `<p:spTgt spid="${shapeIn(xml, n)}"/>`));
  const old = (): string => deck([boxes("Skiff", "Gig")], [0], by("Skiff", "Gig"));
  expect(await told(deck([boxes("Skiff", "Gig", "Barge")], [0], by("Skiff", "Gig")), old())).toEqual([
    '- slide 1: its other boxes come in one by one, and the new "The barge" stands there from the start. Let it come in with an effect like theirs, in its turn, or say in your reply that it does not.',
  ]);
  expect(await told(deck([boxes("Skiff", "Gig", "Barge")], [0], by("Skiff", "Gig", "Barge")), old())).toEqual([]);
  // Where a box stood there from the start before, a new one may too.
  expect(await told(deck([boxes("Skiff", "Gig", "Barge")], [0], by("Skiff")), deck([boxes("Skiff", "Gig")], [0], by("Skiff")))).toEqual([]);

  const list = (...lines: readonly string[]): GSlide => ({ layout: "Title and Content", pieces: [titleOf("What to do"), contentOf([...lines])] });
  const lines = (n: number): Edit => coming((xml) => Array.from({ length: n }, (_, k) => `<p:spTgt spid="${shapeIn(xml, "Content 2")}"><p:txEl><p:pRg st="${k}" end="${k}"/></p:txEl></p:spTgt>`));
  const three = ["Tar the slip", "Mend the gate", "Paint the loft"];
  expect(await told(deck([list(...three)], [0], lines(2)), deck([list(...three.slice(0, 2))], [0], lines(2)))).toEqual([
    '- slide 1: the lines of "Content 2" come in one by one, and "Paint the loft" stands there from the start. Give each line an effect of its own, in its turn, or say in your reply that they do not come in.',
  ]);
  expect(await told(deck([list(...three)], [0], lines(3)), deck([list(...three.slice(0, 2))], [0], lines(2)))).toEqual([]);
});

it("names a new slide that is hidden among shown ones as the one it was made from, and none put beside hidden ones", async () => {
  const hidden = (all: readonly GSlide[], ...at: readonly number[]): string => deck(all, at, (xml) => xml.replace(/<p:sld /u, '<p:sld show="0" '));
  const slides = WORDS.map((w) => slide(w));
  const old = (): string => hidden(slides, 1);
  expect(await told(hidden([...slides, slide("Paint")], 1, 4), old())).toEqual([
    "- slide 5: this new slide is hidden, as slide 2 is that it was made from: a show passes over it. Show it, unless it is meant to be hidden: then say so in your reply.",
  ]);
  expect(await told(hidden([...slides, slide("Paint")], 1), old())).toEqual([]);
  expect(await told(hidden([...slides.slice(0, 2), slide("Paint"), ...slides.slice(2)], 1, 2), old())).toEqual([]);
});
