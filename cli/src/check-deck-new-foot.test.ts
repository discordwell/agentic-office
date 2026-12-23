// ao check on a new slide without the slide number and the footer that the deck's other slides show.
import { afterEach, expect, it } from "vitest";
import { LAYOUTS, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { runAo } from "./cli.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentOf, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const foot = (what: "both" | "footer" | "none"): GPiece[] => [
  ...(what === "none" ? [] : [{ kind: "shape", name: "foot words", ph: { type: "ftr", idx: 11 }, body: { paras: [{ runs: [{ text: "The orchard book" }] }] } } as const]),
  ...(what === "both" ? [{ kind: "shape", name: "foot number", ph: { type: "sldNum", idx: 12 }, body: { paras: [{ runs: [{ text: "2", field: "slidenum" }] }] } } as const] : []),
];
const slide = (title: string, lines: readonly string[], shown: "both" | "footer" | "none" = "both", layout: GSlide["layout"] = "Title and Content"): GSlide => ({ layout, pieces: [titleOf(title), contentOf(lines), ...foot(shown)] });

const OLD = [slide("Apples", ["Picked in the last week of August"]), slide("Pears", ["Picked in the first week of October"]), slide("Plums", ["Dried on the south wall for the winter"])];
const NEW = ["Picked from the hedge by the lower gate"];

/** The deck's own slides with `more` after the first `at` of them, against the deck as it was. */
async function said(more: readonly GSlide[], at = 1, old: readonly GSlide[] = OLD): Promise<string[]> {
  const deck = (slides: readonly GSlide[]): Uint8Array => smallDeck("Orchard", slides);
  const { text } = await runAo(["check", written("Orchard.pptx", deck([...old.slice(0, at), ...more, ...old.slice(at)])), "--against", written("Orchard, as it was.pptx", deck(old))], { PATH: "" });
  return text.split("\n").filter((l) => l.includes("without the"));
}

it("names all such slides once, with what each lacks and the slide to copy it from", async () => {
  expect(await said([slide("Quinces", NEW, "none"), slide("Medlars", ["Kept in straw until they are soft enough"], "none")])).toEqual([
    "- slides 2 and 3: new, and without the slide number and footer that the deck's other slides show. Copy them from slide 1 (python-pptx: for each q of prs.slides[0].placeholders whose placeholder_format.type is SLIDE_NUMBER or FOOTER, append copy.deepcopy(q._element) to the new slide's shapes._spTree, with a shape id that no other shape there has).",
  ]);
  expect(await said([slide("Quinces", NEW, "footer")])).toEqual([expect.stringContaining("slide 2: new, and without the slide number that the deck's other slides show. Copy it from slide 1 ")]);
});

it("says nothing of one that shows them, of a section or a closing slide, or in a deck whose slides do not all show them", async () => {
  expect(await said([slide("Quinces", NEW)])).toEqual([]);
  expect(await said([slide("Quinces", NEW, "none", LAYOUTS.find((l) => l.type === "secHead")?.name)])).toEqual([]);
  expect(await said([slide("Thank you", ["Come and see us on any Sunday in May"], "none")], 3)).toEqual([]);
  expect(await said([slide("Quinces", NEW, "none")], 1, OLD.slice(1))).toEqual([]);
  expect(await said([slide("Quinces", NEW, "none")], 1, [...OLD, slide("Cherries", ["Netted before the starlings find them"], "none")])).toEqual([]);
});
