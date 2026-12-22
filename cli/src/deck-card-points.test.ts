// Points typed with a bullet in a card, `• Oars dried by the stove`, are a list there: one bullet each, the deck's own
// where its cards draw one, and a second line that stands under the words and not under the bullet. Read from the saved
// file, in a new deck whose cards are drawn as another's and in one of ao's own.
import { writeFileSync } from "node:fs";
import { join } from "node:path";
import { afterAll, describe, expect, test } from "vitest";
import { box, type GPiece, type GSlide } from "@agentic-office/bench/generator/pptx";
import { effectivePara, type PieceModel } from "@agentic-office/service/core/pml";
import { ao } from "./testing/deck-folder.ts";
import { removeCopies, written } from "./testing/files.ts";
import { savedDeck } from "./testing/foot.ts";
import { freeFile } from "./testing/like-deck.ts";
import { smallDeck } from "./testing/small-deck.ts";

afterAll(removeCopies);

const words = (name: string, x: number, y: number, h: number, lines: readonly string[], size: number, bullet: boolean): GPiece => ({
  kind: "shape",
  name,
  textBox: true,
  box: box(x, y, 3.4, h),
  body: { paras: lines.map((text) => ({ runs: [{ text, size, color: { rgb: "2B2326" } }], ...(bullet ? { bullet: { char: "–" } } : {}) })) },
});
const card = (i: number, bullet: boolean): GPiece[] => [
  { kind: "shape", name: "Card", box: box(0.7 + 4.1 * i, 1.6, 3.8, 3.4), fill: { rgb: "F4EEE6" } },
  words("Card head", 0.9 + 4.1 * i, 1.8, 0.5, [["Salt", "Rope", "Tar"][i] ?? ""], 20, false),
  words("Card text", 0.9 + 4.1 * i, 2.5, 1.6, ["Kept dry", "Turned weekly"], 14, bullet),
];
const page = (title: string, ...pieces: readonly GPiece[]): GSlide => ({
  layout: "Blank",
  pieces: [{ ...words("Head", 0.7, 0.4, 0.7, [title], 30, false), box: box(0.7, 0.4, 11, 0.7) } as GPiece, ...pieces],
});
/** A deck of a cover and a row of three cards, whose points it draws with a dash, or with nothing. */
const store = (bullet: boolean): Uint8Array =>
  smallDeck("Store", [page("The net store"), page("What it holds", ...card(0, bullet), ...card(1, bullet), ...card(2, bullet))]);

const POINTS = ["Oars dried by the stove through the winter, and oiled twice", "Sails mended", "Two new anchors"];
const typed = (mark: string): string => `content: pieces\n${["Boats", "Shed"].map((h) => `  - heading: ${h}\n    text:\n${POINTS.map((p) => `      ${mark}${p}\n`).join("")}`).join("")}`;

const every = (ps: readonly PieceModel[], path: readonly number[] = []): { readonly p: PieceModel; readonly path: readonly number[] }[] =>
  ps.flatMap((p, i) => [{ p, path: [...path, i] }, ...every(p.children, [...path, i])]);

interface Point {
  readonly text: string;
  readonly bullet: string;
  /** The bullet stands left of the words, whose later lines start where the first does. */
  readonly hangs: boolean;
}

/** The points of the first card on the last slide of the file. */
function points(file: string): Point[] {
  const { deck } = savedDeck(file);
  const slide = deck.slides.at(-1);
  if (slide === undefined) return [];
  const all = every(slide.pieces).flatMap(({ p, path }) =>
    (p.text?.paragraphs ?? []).map((q, i) => {
      const e = effectivePara(deck, slide, { piece: path }, i);
      return { text: q.runs.map((r) => ("text" in r ? r.text : "")).join(""), bullet: e.bullet.kind === "char" ? e.bullet.char : e.bullet.kind, hangs: e.marL > 0 && e.indent < 0 };
    }),
  );
  return all.filter((x) => POINTS.some((p) => x.text.includes(p))).slice(0, POINTS.length);
}

/** A new deck with the cards on one slide, like the store's where `like` is its bytes. */
async function made(name: string, like: Uint8Array | null, mark: string): Promise<Point[]> {
  const file = freeFile(`${name}.pptx`);
  expect(await ao("new", file, ...(like === null ? [] : ["--like", written(`${name} old.pptx`, like)]))).toMatchObject({ exit: 0 });
  writeFileSync(join(`${file}.ao`, "slides", "09.md"), `# slide · layout "${like === null ? "Title and Content" : "Title and cards"}"\ntitle: Ready for spring\n${typed(mark)}`);
  expect(await ao("save", file)).toMatchObject({ exit: 0 });
  return points(file);
}

describe("points typed with a bullet in a card", () => {
  test("have the deck's own bullet once, where its cards draw one", async () => {
    expect((await made("Dashes", store(true), "• ")).map((p) => [p.text, p.bullet])).toEqual(POINTS.map((text) => [text, "–"]));
  });

  test("are a list in cards that draw none, and lines typed without one stay plain there", async () => {
    expect(await made("Plain", store(false), "• ")).toEqual(POINTS.map((text) => ({ text, bullet: "•", hangs: true })));
    expect((await made("Bare", store(false), "")).map((p) => [p.text, p.bullet])).toEqual(POINTS.map((text) => [text, "none"]));
  });

  test("are a list in a card of a new deck of ao's own", async () => {
    expect(await made("Fresh", null, "• ")).toEqual(POINTS.map((text) => ({ text, bullet: "•", hangs: true })));
  });
});
