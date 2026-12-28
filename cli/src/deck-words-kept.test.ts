// What a save keeps of a deck's words that it once refused or lost: names to fill in, a typed dash, a size on spaces, a
// line's own edge, the look of a line's words beside a large first letter, and a comment on a box that goes.
import { readFileSync, writeFileSync } from "node:fs";
import { afterEach, describe, expect, it } from "vitest";
import { ao, slidePath } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { boxOf, contentOf, deckPart, smallDeck, titleOf } from "./testing/small-deck.ts";

afterEach(removeCopies);

const SLIDE = "/ppt/slides/slide1.xml";
const deck = (...pieces: Parameters<typeof smallDeck>[1][number]["pieces"]): string => written("Berths.pptx", smallDeck("Berths", [{ layout: "Title and Content", pieces: [titleOf("Berths"), ...pieces] }]));

/** The deck saved with its first slide's text as `change` makes it: the answer, and the slide's XML. */
async function saved(file: string, change: (text: string) => string): Promise<{ readonly text: string; readonly exit: number; readonly xml: string }> {
  await ao("open", file);
  const path = slidePath(file, 1);
  const was = readFileSync(path, "utf8");
  const now = change(was);
  if (now === was) throw new Error("nothing was edited");
  writeFileSync(path, now);
  const { text, exit } = await ao("save", file);
  return { text, exit, xml: deckPart(file, SLIDE) };
}

describe("a deck's words as a save writes them", () => {
  it("hold names to fill in, in brackets of either kind, and no tag of HTML's", async () => {
    const file = deck(contentOf(["Dear guest", "Your berth is free"]));
    const named = await saved(file, (t) => t.replace("Dear guest", "Dear «Name» and <First name>").replace(/^( +)(\{\w+\} • Your berth.*)$/mu, "$1$2\n$1• Until <Date>"));
    expect(named.exit).toBe(0);
    expect(named.xml).toContain("Dear «Name» and &lt;First name&gt;");
    expect(named.xml).toContain("Until &lt;Date&gt;");
    const tagged = await saved(file, (t) => t.replace("is free", "is <span>free</span>"));
    expect([tagged.exit, tagged.text]).toEqual([1, expect.stringContaining("angle brackets")]);
  });

  it("keep a dash typed after the bullet, and a line's own look beside a large first letter", async () => {
    const lines = [{ runs: [{ text: "B", size: 40, color: { rgb: "C00000" } }, { text: "oats pay in May" }] }, { runs: [{ text: "Guests pay in June" }] }];
    const { exit, xml } = await saved(deck({ ...contentOf([]), body: { paras: lines } } as ReturnType<typeof contentOf>), (t) => t.replace(/^( +).*oats pay in May$/mu, "$&\n$1• - and dues"));
    expect(exit).toBe(0);
    expect(xml).toContain("<a:t>- and dues</a:t>");
    expect(/<a:r>(?:(?!<a:r>).)*- and dues/u.exec(xml)?.[0]).not.toMatch(/C00000|sz="4000"/u);
  });

  it("take a size where they are spaces alone", async () => {
    const { exit, xml } = await saved(deck(boxOf("Gap", 5, "   ", { size: 20 })), (t) => t.replace("text 20 pt", "text 24 pt"));
    expect([exit, /sz="2400"[^>]*>(?:(?!<a:t>).)*<a:t> {3}</u.test(xml)]).toEqual([0, true]);
  });
});

describe("a table's rows as a save writes them", () => {
  it("lose one column and gain another in one save", async () => {
    const table = { kind: "table", name: "Fees", box: { x: 914_400, y: 1_828_800, w: 5_486_400, h: 1_463_040 }, rows: [["Boat", "2026", "2027"], ["Gig", "120", "124"], ["Yawl", "180", "185"]] } as const;
    const fresh = ["Crew", "2", "3"];
    const { exit, xml } = await saved(deck(table), (t) => t.replace(/^( +)\| \{\w+\} [^|]*\| (\{\w+\} [^|]*)\| (\{\w+\} [^|]*)\|$/gmu, (_, pad: string, a: string, b: string) => `${pad}| ${a}| ${fresh.shift() ?? ""} | ${b}|`));
    expect([exit, [...xml.matchAll(/<a:tr\b.*?<\/a:tr>/gsu)].map((r) => [...r[0].matchAll(/<a:t>([^<]*)/gu)].map((m) => m[1]))]).toEqual([0, [["2026", "Crew", "2027"], ["120", "2", "124"], ["180", "3", "185"]]]);
  });
});
