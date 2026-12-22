// A look put back keeps the words' emphasis, on a new deck: body text whose size is set by hand shows a ⚑ line under
// each paragraph, and deleting those lines puts the placeholder's own size back while bold and italic paragraphs stay
// bold and italic, as their marks in the folder show them. Emphasis the words add is their own, so no ⚑ line names
// it. Words set plain where the template draws them bold depart from it, on a deck as opened with no offer to put
// them back, since the look is its author's; a title's emphasis a save set departs too, since titles follow the
// deck's look, and deleting the ⚑ line puts it back.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { effectiveRun, readDeck } from "@agentic-office/service/core/pml";
import { ao, edit, openedAsMade, reread, slidePath } from "./testing/deck-folder.ts";
import { partsRewritten } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const SLIDE = [
  '# slide · layout "Title and Content"',
  "title: Two ways to book a hall",
  "content:",
  "  **Old way: a list on the door**",
  "  Bookings clash on busy evenings",
  "  *Source: the caretaker's diary, autumn*",
  "",
].join("\n");

const BACK = "(delete this line to put it back)";
const backs = (t: string): string[] =>
  t.split("\n").filter((l) => l.trim().startsWith("⚑") && l.endsWith(BACK));

/** A new deck whose second slide is `slide`, saved. */
async function deckWith(name: string, slide: string): Promise<string> {
  const file = written(name, new Uint8Array());
  rmSync(file);
  await ao("new", file);
  writeFileSync(join(`${file}.ao`, "slides/01a.md"), slide);
  if ((await ao("save", file)).exit !== 0) throw new Error("the slide was not added");
  return file;
}

/** Slide n's file with every put-back ⚑ line deleted, then saved: the save's exit. */
async function putBack(file: string, n: number): Promise<number> {
  const path = slidePath(file, n);
  const lines = readFileSync(path, "utf8").split("\n");
  writeFileSync(path, lines.filter((l) => backs(l).length === 0).join("\n"));
  return (await ao("save", file)).exit;
}

/** Whether every run of the paragraph of slide n whose words are `words` is drawn so, by the saved deck's model. */
function drawn(file: string, n: number, words: string, look: "bold" | "italic"): boolean {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  const slide = deck.model.slides[n - 1];
  if (slide === undefined) throw new Error(`no slide ${n}`);
  for (const [k, piece] of slide.pieces.entries())
    for (const [p, para] of (piece.text?.paragraphs ?? []).entries()) {
      const text = para.runs.map((r) => (r.kind === "text" ? r.text : "")).join("");
      if (text !== words) continue;
      return para.runs.every(
        (r, i) => r.kind !== "text" || effectiveRun(deck.model, slide, { piece: [k] }, p, i)[look],
      );
    }
  throw new Error(`no paragraph reads ${words}`);
}

/** The run that draws `words` in a slide's XML with `attr` set on it. */
function runWith(xml: string, words: string, attr: string): string {
  const at = xml.indexOf(`<a:t>${words}</a:t>`);
  const start = xml.lastIndexOf("<a:r>", at);
  if (at < 0 || start < 0) throw new Error(`no run reads ${words}`);
  const run = xml.slice(start, at);
  const set = run.includes("<a:rPr")
    ? run.replace(/<a:rPr\b/u, `<a:rPr ${attr}`)
    : run.replace("<a:r>", `<a:r><a:rPr ${attr}/>`);
  return xml.slice(0, start) + set + xml.slice(at);
}

describe("a look put back", () => {
  it("keeps bold and italic paragraphs bold and italic while their size goes back to the placeholder's", async () => {
    const file = await deckWith("Emphasis.pptx", SLIDE);
    edit(file, 2, /^\{[a-z0-9]+\} content · /u, (l) =>
      l.replace(/( · x [\d.]+ y [\d.]+ w [\d.]+ h [\d.]+)/u, "$1 · text 14 pt"),
    );
    const set = await ao("save", file);
    const path = slidePath(file, 2);
    const flagged = readFileSync(path, "utf8");
    writeFileSync(
      path,
      flagged
        .split("\n")
        .filter((l) => !backs(l).length)
        .join("\n"),
    );
    const back = await ao("save", file);
    const now = await reread(file, 2);
    expect({
      set: set.exit,
      flagged: backs(flagged).length > 0,
      named: backs(flagged).filter((l) => /\b(?:bold|italic)\b/u.test(l)),
      back: back.exit,
      bold: now.includes("**Old way: a list on the door**"),
      italic: now.includes("*Source: the caretaker's diary, autumn*"),
      size: backs(now),
    }).toEqual({ set: 0, flagged: true, named: [], back: 0, bold: true, italic: true, size: [] });
  });

  it("names words set plain where the template draws them bold, on a deck as opened offering no put back", async () => {
    const made = await deckWith(
      "Unbolded.pptx",
      [
        '# slide · layout "Title and Content"',
        "title: Hall bookings",
        "content:",
        "  Set plain by hand",
        "  Drawn as the template draws it",
        "",
      ].join("\n"),
    );
    // The master draws first-level body text bold; one paragraph's run is set plain by hand.
    const bytes = partsRewritten(
      new Uint8Array(readFileSync(made)),
      (d) => [d.slides[1]?.master, d.slides[1]?.part].filter((x) => x !== undefined),
      (xml, part) =>
        part.includes("slideMaster")
          ? xml.replace(
              /(<p:bodyStyle>[\s\S]*?<a:lvl1pPr\b[\s\S]*?<a:defRPr)\b([^>]*)/u,
              (_, head: string, rest: string) => `${head} b="1"${rest.replace(/ b="[^"]*"/u, "")}`,
            )
          : runWith(xml, "Set plain by hand", 'b="0"'),
    );
    const file = written("Unbolded again.pptx", bytes);
    expect((await openedAsMade(file)).exit).toBe(0);
    const path = slidePath(file, 2);
    const flagged = readFileSync(path, "utf8");
    const plainFlag = (l: string): boolean => l.trim().startsWith("⚑") && /\bnot bold\b/u.test(l);
    writeFileSync(
      path,
      flagged
        .split("\n")
        .filter((l) => !plainFlag(l))
        .join("\n"),
    );
    const back = (await ao("save", file)).exit;
    expect({
      named: flagged.split("\n").filter(plainFlag).length,
      offered: backs(flagged).length,
      back,
      plain: drawn(file, 2, "Set plain by hand", "bold"),
      template: drawn(file, 2, "Drawn as the template draws it", "bold"),
    }).toEqual({ named: 1, offered: 0, back: 0, plain: false, template: true });
  });

  it("names a title's emphasis set by hand and puts the title's own look back, while body text keeps its italic", async () => {
    const file = await deckWith(
      "Headings.pptx",
      [
        '# slide · layout "Title and Content"',
        "title: *A title set in italic*",
        "content:",
        "  Bookings clash on busy evenings",
        "  *An italic source line*",
        "",
      ].join("\n"),
    );
    const flagged = readFileSync(slidePath(file, 2), "utf8");
    const back = await putBack(file, 2);
    const now = await reread(file, 2);
    expect({
      named: backs(flagged).filter((l) => /\bitalic\b/u.test(l)).length,
      back,
      title: drawn(file, 2, "A title set in italic", "italic"),
      flags: backs(now),
      body: drawn(file, 2, "An italic source line", "italic"),
    }).toEqual({ named: 1, back: 0, title: false, flags: [], body: true });
  });
});
