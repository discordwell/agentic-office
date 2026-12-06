// A deck save's receipt agrees with the file it wrote, on generated decks: a raw no-break space and ⍽ are one
// character, every line under a new piece is written or named, a frame the save refits is named, a data label under
// a series renamed in the same save is written, a section whose slides stay is not named, and a long line's before
// and after show the words that changed; a deck-wide change claims no slide it changed as unchanged, and a line that
// takes a kept word out of its marks is named in the folder's words.
import { readdirSync, readFileSync, renameSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { DEFAULT_LIMITS, openPackage, partXml } from "@agentic-office/service/core";
import { readDeck, type PieceModel } from "@agentic-office/service/core/pml";
import { afterEach, describe, expect, it } from "vitest";
import { ao, edit, notesLine, notesOf, reread, slidePath } from "./testing/deck-folder.ts";
import { boldRunOn, chartLabelOn, generatedDeck, langOn } from "./testing/decks.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

/** Every piece of slide n of the file on disk, members included, as the deck's own model reads it. */
function piecesOf(file: string, n: number): PieceModel[] {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  const all = (ps: readonly PieceModel[]): PieceModel[] =>
    ps.flatMap((p) => [p, ...all(p.children)]);
  return all(deck.model.slides[n - 1]?.pieces ?? []);
}

const head = (text: string): string => text.split("\n")[0] ?? "";

describe("a no-break space in a deck's lines", () => {
  it("is written and said written when a line types it raw, as the file then shows it as ⍽", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const { n, line } = notesLine(file);
    edit(file, n, line, (l) => l.replace(/ (\S+)$/u, " $1"));
    const save = await ao("save", file);
    expect({
      head: head(save.text),
      notWritten: save.text.includes("Not written"),
      held: /^ {2}\{[a-z0-9]+\} \S.*⍽\S+$/mu.test(notesOf(await reread(file, n))),
    }).toEqual({ head: "Saved Deck.pptx: 1 change written.", notWritten: false, held: true });
  });

  it("is a no-break space in the file when an alt: line writes ⍽, not the sign", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    edit(file, 3, /^ {2}alt: \S/u, () => "  alt: Photo⍽for the riders");
    await ao("save", file);
    const alts = piecesOf(file, 3).map((p) => p.alt);
    expect({
      nbsp: alts.includes("Photo for the riders"),
      sign: alts.some((a) => a?.includes("⍽")),
    }).toEqual({
      nbsp: true,
      sign: false,
    });
  });
});

describe("the lines under a new chart", () => {
  it("writes its alt text, and names its legend line as not written", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    edit(
      file,
      2,
      /^notes \{/u,
      (l) =>
        `chart column · x 1.00 y 4.50 w 6.00 h 2.50\n  title: Riders\n  categories: Q1 · Q2\n  series "Riders": 10 · 20\n  legend: right\n  alt: Riders by quarter\n${l}`,
    );
    const save = await ao("save", file);
    const legend = save.text
      .split("\n")
      .find((l) => / line \d+: not written: a save sets no chart's legend/u.test(l));
    expect({
      alt: piecesOf(file, 2).some((p) => p.kind === "chart" && p.alt === "Riders by quarter"),
      legend: legend !== undefined,
    }).toEqual({ alt: true, legend: true });
  });
});

describe("a frame the save refits", () => {
  it("is named with its box before and after when no line moved or sized it", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const table =
      /^\{([a-z0-9]+)\} content · table [^\n]*? · x [\d.]+ y [\d.]+ w [\d.]+ h ([\d.]+)/mu.exec(
        readFileSync(slidePath(file, 4), "utf8"),
      );
    edit(
      file,
      4,
      /^ {2}\| \{[a-z0-9]+\} General /u,
      (l) => `${l}\n  | Water | $1.00M | $1.10M | 10.0% |`,
    );
    const save = await ao("save", file);
    const lines = save.text.split("\n");
    const at = lines.indexOf("Refit by the save, though no line moved or sized them:");
    expect({
      section: at >= 0,
      named: lines
        .slice(at + 1)
        .some((l) => l.includes(`{${table?.[1] ?? ""}}`) && l.includes(`h ${table?.[2] ?? ""} → `)),
    }).toEqual({ section: true, named: true });
  });
});

describe("a chart's data label under a series renamed in the same save", () => {
  it("is written in that save", async () => {
    const file = written("Deck.pptx", chartLabelOn(generatedDeck("briefing.12"), 2, "FY25"));
    await ao("open", file);
    edit(file, 6, /^ {2}series "Revenue": /u, (l) => l.replace('"Revenue"', '"Income"'));
    edit(file, 6, /^ {2}label "Revenue" 2: /u, () => '  label "Income" 2: FY 2025');
    const save = await ao("save", file);
    expect({
      head: head(save.text),
      label: (await reread(file, 6)).includes('  label "Income" 2: FY 2025'),
    }).toEqual({ head: "Saved Deck.pptx: 2 changes written.", label: true });
  });
});

describe("sections in a save's receipt", () => {
  it("moves a slide into the section its head line names when that section is beside where it lands", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const moved = slidePath(file, 6);
    renameSync(moved, join(`${file}.ao`, "slides", "03a.md"));
    const save = await ao("save", file);
    const deckMd = readFileSync(join(`${file}.ao`, "deck.md"), "utf8");
    const costs = deckMd.slice(deckMd.indexOf('## section "Costs and next steps"'));
    expect({
      exit: save.exit,
      inCosts: costs.includes("· Next steps"),
      setAgain: save.text.includes("set again"),
    }).toEqual({
      exit: 0,
      inCosts: true,
      setAgain: false,
    });
  });

  it("names only the sections whose slides change when the save sets them again", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    edit(file, 3, /^# /u, (l) => l.replace(/section "[^"]*"/u, 'section "Middle"'));
    const save = await ao("save", file);
    const deckMd = readFileSync(join(`${file}.ao`, "deck.md"), "utf8");
    expect({
      exit: save.exit,
      middle: /## section "Middle"\nslides\/03-/u.test(deckMd),
      costs: /## section "Costs and next steps"\nslides\/04-/u.test(deckMd),
      named: save.text.includes('"Costs and next steps"'),
    }).toEqual({ exit: 0, middle: true, costs: true, named: false });
  });
});

describe("a long line's before and after", () => {
  it("shows the words that changed when they are past where a receipt cuts a line", async () => {
    const file = written("Deck.pptx", generatedDeck("briefing.6"));
    await ao("open", file);
    const { n, line } = notesLine(file);
    const long =
      "The board asked for the figures by fund, by year and by route, with the changes since the last plan shown";
    edit(file, n, line, (l) => l.replace(/(\{[a-z0-9]+\} ).*$/u, `$1${long} plainly`));
    await ao("save", file);
    edit(file, n, line, (l) => l.replace(/ plainly$/u, " in full"));
    const save = await ao("save", file);
    const name = readdirSync(join(`${file}.ao`, "slides")).find((f) =>
      f.startsWith(String(n).padStart(2, "0")),
    );
    const said = save.text.split("\n").find((l) => l.startsWith(`- slides/${name ?? ""} line `));
    expect({
      before: said?.includes("plainly") === true,
      after: said?.includes("in full") === true,
    }).toEqual({
      before: true,
      after: true,
    });
  });
});

/** Each slide's XML in the file on disk, by its part. */
function slideXml(file: string): Map<string, string> {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  if (!opened.ok) throw new Error("the deck does not open");
  const deck = readDeck(opened.doc);
  if (!deck.ok) throw new Error("the deck does not read");
  return new Map(
    deck.model.slides.map((s) => {
      const x = partXml(opened.doc, s.part);
      return [s.part, x?.ok === true ? x.xml.text : ""] as const;
    }),
  );
}

describe("a change to the whole deck", () => {
  it("claims as proven unchanged only the slides whose parts it left as they were", async () => {
    const file = written("Deck.pptx", langOn(generatedDeck("briefing.6"), 2, "fr-FR"));
    await ao("open", file);
    const before = slideXml(file);
    const deckMd = join(`${file}.ao`, "deck.md");
    writeFileSync(
      deckMd,
      readFileSync(deckMd, "utf8").replace(/^language:.*$/mu, "language: en-GB"),
    );
    const save = await ao("save", file);
    const after = slideXml(file);
    const same = [...before].filter(([part, xml]) => after.get(part) === xml).length;
    const claimed = Number(/Proven unchanged: the other (\d+) slides?/u.exec(save.text)?.[1] ?? 0);
    expect({ exit: save.exit, changed: before.size - same > 0, claimed }).toEqual({
      exit: 0,
      changed: true,
      claimed: same,
    });
  });
});

describe("a line that takes a kept word out of its marks", () => {
  it("is not written, with why in the folder's words", async () => {
    const file = written("Deck.pptx", boldRunOn(generatedDeck("briefing.6"), 2));
    await ao("open", file);
    // The bold words lose their last letter from the marks: "**Words**" becomes "**Word**s".
    edit(file, 2, /\*\*[^*]+\*\*/u, (l) => l.replace(/([^*\s])\*\*($|[^\w*])/u, "**$1$2"));
    const save = await ao("save", file);
    const why = save.text.split("\n").find((l) => l.includes(". Not written: ")) ?? "";
    expect({
      named: why !== "",
      tool: /\bdoc\.\w+/u.test(why),
      said: why.includes("a save sets no marks"),
    }).toEqual({
      named: true,
      tool: false,
      said: true,
    });
  });
});
