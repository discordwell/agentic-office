// A piece's line typed again without its `words X on Y` changes its words alone: a cover's words in its layout's
// colours, words on a slide dark by its colour map, words over a panel, a card and a group's member keep their colours
// and fills. A line that lost that clause and nothing else asks for the usual colours in place of the piece's own, its
// words then in a colour that reads on what is behind them; of a piece with none of its own it asks nothing.
import { readFileSync, rmSync, writeFileSync } from "node:fs";
import { join } from "node:path";
import { box, writePptx, type GColor, type GPiece } from "@agentic-office/bench/generator/pptx";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { effectiveRun, readDeck, type PieceModel } from "@agentic-office/service/core/pml";
import { afterEach, expect, it } from "vitest";
import { ao, edit, slidePath, slideWith } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";

afterEach(removeCopies);

const [NAVY, WHITE, INK]: GColor[] = [{ rgb: "14304A" }, { rgb: "FFFFFF" }, { rgb: "1B1F2A" }];
const THEME = {
  name: "Office",
  colors: {
    ...{ dk1: "1B1F2A", lt1: "FFFFFF", dk2: "14304A", lt2: "E7E6E6", accent1: "1F4E79", accent2: "C55A11" },
    ...{ accent3: "70AD47", accent4: "FFC000", accent5: "5B9BD5", accent6: "A5A5A5" },
    ...{ hlink: "0563C1", folHlink: "954F72" },
  },
  major: "Calibri Light",
  minor: "Calibri",
};

interface Look {
  readonly at: readonly [number, number, number, number];
  readonly ink?: GColor | undefined;
  readonly fill?: GColor | undefined;
}
const shape = (name: string, geom: string | null, words: string | null, look: Look): GPiece => ({
  kind: "shape",
  name,
  ...(geom === null ? { textBox: true } : { geom }),
  box: box(...look.at),
  ...(look.fill === undefined ? {} : { fill: look.fill }),
  ...(words === null
    ? {}
    : { body: { paras: [{ runs: [{ text: words, ...(look.ink === undefined ? {} : { color: look.ink }) }] }] } }),
});
const title = (words: string): GPiece => ({
  kind: "shape",
  name: "Title 1",
  ph: { type: "title", idx: 0 },
  body: { paras: [{ runs: [{ text: words }] }] },
});

/** Titles in the usual 14304A on white, and a slide each of a dark map, a panel, and cards beside a group. */
const lichen = (): Uint8Array =>
  writePptx({
    title: "Lichen",
    theme: THEME,
    sectionTitleSize: 40,
    charts: [],
    media: [],
    slides: [
      ...["Lichen walks", "Lichen tables", "Lichen rules"].map((t) => ({
        layout: "Title Only" as const,
        pieces: [title(t)],
      })),
      {
        layout: "Title Only",
        darkColorMap: true,
        pieces: [
          title("Lamps on the ridge"),
          shape("Note 2", null, "Lit from dusk", { at: [1, 2, 8, 0.6] }),
          shape("Note 3", null, "Green to the left", { at: [1, 3, 8, 0.6], ink: { rgb: "FFC000" } }),
        ],
      },
      {
        layout: "Title Only",
        pieces: [
          title("Field board"),
          shape("Panel 2", "rect", null, { at: [0.8, 1.8, 8.6, 3], fill: NAVY }),
          shape("Note 3", null, "Wet at noon", { at: [1, 2, 8, 0.6], ink: WHITE }),
          shape("Note 4", null, "Dry at six", { at: [1, 3, 8, 0.6], ink: INK, fill: { rgb: "FFC000" } }),
        ],
      },
      {
        layout: "Title Only",
        pieces: [
          title("Drawers"),
          shape("Card 2", "roundRect", "Forty drawers", { at: [1, 2, 3, 1.6], ink: WHITE, fill: NAVY }),
          shape("Card 3", "roundRect", "Nine lenses", { at: [5, 2, 3, 1.6], fill: { rgb: "FFF2CC" } }),
          {
            kind: "group",
            name: "Group 4",
            box: box(1, 4, 8, 1),
            children: [
              shape("Tile 5", "rect", "Two cabinets", { at: [1, 4, 3.8, 1], ink: WHITE, fill: NAVY }),
              shape("Tile 6", null, "One lamp", { at: [5.2, 4, 3.8, 1] }),
            ],
          },
        ],
      },
    ],
  });

interface Drawn {
  readonly inks: readonly string[];
  readonly fill: PieceModel["fill"];
}
/** What each text piece's words are drawn in, and its fill, by its first paragraph's words. */
function drawn(file: string): Map<string, Drawn> {
  const opened = openPackage(new Uint8Array(readFileSync(file)), DEFAULT_LIMITS, ["presentation"]);
  const d = opened.ok ? readDeck(opened.doc) : null;
  if (d?.ok !== true) throw new Error("the deck does not read");
  const out = new Map<string, Drawn>();
  for (const s of d.model.slides) {
    const visit = (ps: readonly PieceModel[], path: readonly number[]): void =>
      ps.forEach((p, i) => {
        const at = [...path, i];
        const runs = p.text?.paragraphs[0]?.runs ?? [];
        const inks = runs.map((_, k) => effectiveRun(d.model, s, { piece: at }, 0, k).color.rgb.toUpperCase());
        const words = runs.map((r) => (r.kind === "text" ? r.text : "")).join("");
        if (words !== "") out.set(words, { inks: [...new Set(inks)], fill: p.fill });
        visit(p.children, at);
      });
    visit(s.pieces, []);
  }
  return out;
}

const CLAUSE = / · words [^·:]+ on [^·:]+?(?= · |:|$)/u;
/** A piece's line typed again: what ao shows of its fit and its colours left out. */
const typed = (line: string): string => line.replace(CLAUSE, "").replace(/ · fits[^·:]*?(?= · |:|$)/u, "");
const slideOf = (file: string, words: string): number => slideWith(file, new RegExp(words, "u"));

async function opened(): Promise<string> {
  const file = written("Lichen.pptx", lichen());
  expect((await ao("open", file)).exit).toBe(0);
  expect(readFileSync(join(`${file}.ao`, "deck.md"), "utf8")).toContain(
    "A text piece's words are 14304A on FFFFFF, unless its line names other colours.",
  );
  return file;
}

it("a new deck's cover typed again with other words keeps its layout's colours", async () => {
  const file = written("Walks.pptx", new Uint8Array());
  rmSync(file);
  expect((await ao("new", file)).exit).toBe(0);
  const cover = slidePath(file, 1);
  const filled: Record<string, string> = { kicker: "Lichen desk", title: "Lichen walks", subtitle: "Under twelve shades" };
  const lines = readFileSync(cover, "utf8").split("\n").filter((l) => !l.includes("⚑"));
  const words = (l: string): string => l + (filled[/^\{\w+\} (\w+) · /u.exec(l)?.[1] ?? ""] ?? "");
  writeFileSync(cover, lines.map(words).join("\n"));
  ["Walks by length", "Walks by season", "Walks by shade"].forEach((t, i) =>
    writeFileSync(join(`${file}.ao`, "slides", `0${i + 2}-walks.md`), `# slide · layout "Title Only"\ntitle: ${t}\n`),
  );
  expect((await ao("save", file)).exit).toBe(0);
  const before = drawn(file);
  expect(before.get("Lichen walks")?.inks).toEqual(["FFFFFF"]);
  // The three lines as a person types them: a name, a box and the words, two of the three with other words.
  const again = readFileSync(slidePath(file, 1), "utf8");
  expect(again).toMatch(/ title · .* · words FFFFFF on 14304A$/mu);
  const typedOver = again.replace(
    /^(\{\w+\} (?:kicker|title|subtitle) · x \S+ y \S+ w \S+ h \S+).*\n {2}\{\w+\} (.*)$/gmu,
    (_, line: string, w: string) => `${line}: ${w === "Lichen walks" ? "Lichen walks 2027" : w === "Lichen desk" ? "Lichen room" : w}`,
  );
  expect(typedOver).toContain(": Lichen walks 2027");
  writeFileSync(slidePath(file, 1), typedOver);
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  expect(saved.text).toContain("Saved Walks.pptx: 2 changes written.");
  expect(saved.text).not.toMatch(/words set to|fill taken off|⚑/u);
  const now = drawn(file);
  expect(now.get("Lichen walks 2027")).toEqual(before.get("Lichen walks"));
  expect(now.get("Lichen room")).toEqual(before.get("Lichen desk"));
  expect(now.get("Under twelve shades")).toEqual(before.get("Under twelve shades"));
});

it("a line typed again with other words keeps the piece's own colours and fill, whatever is behind it", async () => {
  const file = await opened();
  const before = drawn(file);
  const all: readonly string[] = [
    "Lit from dusk",
    "Green to the left",
    "Wet at noon",
    "Dry at six",
    "Forty drawers",
    "Nine lenses",
    "Two cabinets",
    "One lamp",
  ];
  for (const w of all) edit(file, slideOf(file, w), new RegExp(w, "u"), (l) => typed(l).replace(w, `${w}, 2027`));
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  expect(saved.text).toContain("Saved Lichen.pptx: 8 changes written.");
  const now = drawn(file);
  for (const w of all) expect([w, now.get(`${w}, 2027`)]).toEqual([w, before.get(w)]);
});

it("a line that lost its colours alone asks nothing of a piece with none of its own, and is told so", async () => {
  const file = await opened();
  const bytes = readFileSync(file);
  for (const w of ["Lamps on the ridge", "Lit from dusk", "One lamp"])
    edit(file, slideOf(file, w), new RegExp(w === "Lamps on the ridge" ? " title · " : w, "u"), (l) => l.replace(CLAUSE, ""));
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  expect(readFileSync(file).equals(bytes)).toBe(true);
  expect(saved.text).toContain("Colours these lines leave out stay as they are; for others write `words X on Y` on the line:");
  expect(saved.text).toMatch(/^- slides\/04-\w+\.md line \d+: \{\w+\} words FFFFFF on 1B1F2A$/mu);
  expect(readFileSync(slidePath(file, 4), "utf8")).toContain(" · words FFFFFF on 1B1F2A: Lit from dusk");
});

it("a line that lost its colours alone takes the piece's own off, its words in a colour that reads there", async () => {
  const file = await opened();
  const before = drawn(file);
  const alone = ["Green to the left", "Wet at noon", "Dry at six", "Forty drawers", "Nine lenses", "Two cabinets"];
  for (const w of alone) edit(file, slideOf(file, w), new RegExp(w, "u"), (l) => l.replace(CLAUSE, ""));
  const saved = await ao("save", file);
  expect(saved.exit).toBe(0);
  const now = drawn(file);
  // The usual 14304A shows on no dark slide or panel: words there take the slide's own light text, or keep theirs.
  expect(now.get("Green to the left")).toEqual({ ...before.get("Green to the left"), inks: ["FFFFFF"] });
  expect(saved.text).toMatch(/words set to FFFFFF \(the usual 14304A would not read there\)$/mu);
  expect(now.get("Wet at noon")).toEqual(before.get("Wet at noon"));
  expect(now.get("Dry at six")).toEqual({ inks: ["FFFFFF"], fill: "none" });
  for (const w of ["Forty drawers", "Nine lenses", "Two cabinets"])
    expect([w, now.get(w)]).toEqual([w, { inks: ["14304A"], fill: "none" }]);
  // Four pieces had a fill to take off; the two others are not said to have had one.
  expect(saved.text.match(/its fill taken off/gu)).toHaveLength(4);
  expect(saved.text).not.toContain("⚑");
});
