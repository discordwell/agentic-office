// A line added to a placeholder's body is aligned and spaced as all its lines are, where each of them says so itself, as
// Enter at the end of any of them would give; where they do not agree it is left to the layout.
import { afterEach, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";
import { contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const AFTER = '<a:spcAft><a:spcPts val="900"/></a:spcAft>';
const SET = `<a:pPr algn="ctr"><a:lnSpc><a:spcPct val="130000"/></a:lnSpc>${AFTER}</a:pPr>`;

/** The a:pPr of a line added after the two of a content whose own are `first` and `second`; "" for none. */
async function added(first: string, second: string): Promise<string> {
  const plain = smallDeck("Kite notes", [
    { layout: "Title and Content", pieces: [titleOf("Spools"), contentOf(["Tails go on last", "Two spools tangle"])] },
  ]);
  const set = partsRewritten(
    plain,
    (d) => d.slides.map((s) => s.part),
    (xml) =>
      [["Tails", first], ["Two spools", second]].reduce(
        (x, [words, pPr]) => x.replace(new RegExp(`<a:p>(<a:r>(?:(?!</a:p>)[^])*${words})`, "u"), `<a:p>${pPr}$1`),
        xml,
      ),
  );
  const file = written("kite notes.pptx", set);
  expect((await ao("open", file)).exit).toBe(0);
  edit(file, 1, /Two spools/u, (l) => `${l}\n  • Wind in by eight`);
  expect((await ao("save", file)).exit).toBe(0);
  const line = deckPart(file, "/ppt/slides/slide1.xml").match(/<a:p>(?:(?!<\/a:p>)[^])*Wind in by eight/u)?.[0] ?? "none";
  return /<a:pPr[^]*<\/a:pPr>|<a:pPr[^>]*\/>/u.exec(line)?.[0] ?? "";
}

it("a line added to a body whose lines are all set so is set so", async () => {
  expect(await added(SET, SET)).toBe(SET);
});

it("a line takes only what the lines beside it agree on", async () => {
  expect(await added(SET, `<a:pPr>${AFTER}</a:pPr>`)).toBe(`<a:pPr>${AFTER}</a:pPr>`);
  expect(await added(SET, "")).toBe("");
});
