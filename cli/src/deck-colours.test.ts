// A deck's colours set by a save, on generated decks, as PowerPoint sets them: a theme colour changed on theme.md's
// colours line changes on every slide that draws it, and a piece's own colours are set on its line: a text piece's
// words and the fill behind them, and a wordless shape's fill.
import { readFileSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import {
  effectiveRun,
  readDeck,
  type DeckModel,
  type PieceModel,
} from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit } from "./testing/deck-folder.ts";
import { barOn, generatedDeck } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

function model(file: string): DeckModel {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  return deck.model;
}

/** The colour each slide's first piece draws its first words in, where it has words. */
const titleInks = (d: DeckModel): string[] =>
  d.slides.flatMap((s) => {
    try {
      return [effectiveRun(d, s, { piece: [0] }, 0, 0).color.rgb.toUpperCase()];
    } catch {
      return [];
    }
  });

/** A file of the folder rewritten as an agent's editor would; false where the folder does not let it be written. */
function rewrite(path: string, to: (text: string) => string): boolean {
  try {
    writeFileSync(path, to(readFileSync(path, "utf8")));
    return true;
  } catch {
    return false;
  }
}

/** A piece line with `fact` among its facts: its fact of the same kind replaced, else the fact put before its words. */
function withFact(line: string, kind: RegExp, fact: string): string {
  if (kind.test(line)) return line.replace(kind, fact);
  const colon = line.indexOf(": ");
  return colon < 0 ? `${line} · ${fact}` : `${line.slice(0, colon)} · ${fact}${line.slice(colon)}`;
}

const fillOf = (p: PieceModel | undefined): string | null =>
  p !== undefined && typeof p.fill === "object" && "rgb" in p.fill
    ? p.fill.rgb.toUpperCase()
    : null;

describe("a theme colour changed on theme.md's colours line", () => {
  it("changes on every slide that draws it", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    const before = model(file);
    const inks = titleInks(before);
    const ink = inks[1] ?? "";
    await ao("open", file);
    const path = join(`${file}.ao`, "theme.md");
    const line = readFileSync(path, "utf8")
      .split("\n")
      .find((l) => l.startsWith("colours:"));
    // The theme slot that holds the colour slide 2's title is drawn in.
    const slot = / (\w+) ([0-9A-F]{6})/gu;
    const held = [...(line ?? "").matchAll(slot)].find((m) => m[2] === ink)?.[1] ?? "";
    const wrote = rewrite(path, (t) => t.replace(`${held} ${ink}`, `${held} 7B2D8E`));
    const save = await ao("save", file);
    const after = model(file);
    const was = inks.filter((x) => x === ink).length;
    expect({
      slot: held !== "",
      wrote,
      exit: save.exit,
      theme: after.masters[0]?.theme.colors[held as "dk1"]?.toUpperCase(),
      titles: titleInks(after).filter((x) => x === "7B2D8E").length,
      many: was > 1,
    }).toEqual({ slot: true, wrote: true, exit: 0, theme: "7B2D8E", titles: was, many: true });
  });
});

describe("a piece's own colours on its line", () => {
  it("set a text piece's words and the fill behind them", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    edit(file, 2, /^\{[a-z0-9]+\} title\b/u, (l) =>
      withFact(l, /words [^·:]+ on [^·:]+/u, "words 7B2D8E on F4E1C1"),
    );
    const save = await ao("save", file);
    const d = model(file);
    const slide = d.slides[1];
    const title = slide?.pieces[0];
    expect({
      exit: save.exit,
      ink: slide === undefined ? null : effectiveRun(d, slide, { piece: [0] }, 0, 0).color.rgb,
      fill: fillOf(title),
    }).toEqual({ exit: 0, ink: "7B2D8E", fill: "F4E1C1" });
  });

  it("set a wordless shape's fill", async () => {
    const file = written("Deck.pptx", barOn(generatedDeck("briefing.6"), 2));
    await ao("open", file);
    edit(file, 2, /^\{[a-z0-9]+\} .* · x 0\.50 y 7\.00 /u, (l) =>
      withFact(l, /fill [0-9A-F]{6}/u, "fill 7B2D8E"),
    );
    const save = await ao("save", file);
    const bar = model(file).slides[1]?.pieces.find((p) => p.name === "Bar");
    expect({ exit: save.exit, fill: fillOf(bar) }).toEqual({ exit: 0, fill: "7B2D8E" });
  });
});
