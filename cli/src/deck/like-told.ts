// What ao new --like says of the deck it made: what came of the other deck's look, what of that deck was left out, and
// the words its masters and layouts draw on every slide, which may not be true of the new deck, each with the line
// that changes it.
import type { MadeLikeDeck } from "@agentic-office/service/core";
import { hasText, plainText } from "@agentic-office/service/core/pieces";
import type { DeckModel, PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import { q } from "./change.ts";
import { MASTER_MD, wordsOf } from "./master-words.ts";

const plural = (n: number, one: string, many = `${one}s`): string => `${n} ${n === 1 ? one : many}`;
const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

const inches = (emu: number): string => (emu / 914_400).toFixed(2);

function taken(now: DeckModel): string {
  const layouts = now.masters.reduce((n, m) => n + m.layouts.length, 0);
  const pictures = now.masters.flatMap((m) => [m.shapes, ...m.layouts.map((l) => l.shapes)]).flat(2);
  const n = pictures.filter((p) => p.kind === "picture").length;
  return listed([
    `slides of ${inches(now.size.cx)} × ${inches(now.size.cy)} in`,
    "its colours and fonts",
    `${plural(now.masters.length, "master")} with ${plural(layouts, "layout")}`,
    ...(n === 0 ? [] : [`the ${n === 1 ? "picture" : `${n} pictures`} on them`]),
    ...(now.tableStyles.styles.size === 0 ? [] : ["its table styles"]),
    ...(now.embeddedFonts.length === 0 ? [] : [`the embedded ${listed(now.embeddedFonts.map((f) => f.typeface))}`]),
  ]);
}

const every = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => [p, ...every(p.children)]);
const noted = (s: SlideModel): boolean => s.notes?.body?.paragraphs.some(hasText) === true;

function left(was: DeckModel): string {
  const pieces = was.slides.flatMap((s) => every(s.pieces));
  const of = (kind: PieceModel["kind"]): number => pieces.filter((p) => p.kind === kind).length;
  const notes = was.slides.filter(noted).length;
  const counts = [
    [of("picture"), "picture"],
    [of("chart"), "chart"],
    [of("table"), "table"],
  ] as const;
  return listed([
    `its ${plural(was.slides.length, "slide")} with their words`,
    ...counts.flatMap(([n, one]) => (n === 0 ? [] : [plural(n, one)])),
    ...(notes === 0 ? [] : [`the notes of ${notes}`]),
    ...(was.sections.length === 0 ? [] : [plural(was.sections.length, "section")]),
    "its comments, title, author and dates",
  ]);
}

const textOf = (p: Pick<PieceModel, "text">): string => (p.text?.paragraphs ?? []).map(plainText).join(" ").trim();

/** The footer most of the old slides show, which stays with them; "" for none. */
function oldFooter(was: DeckModel): string {
  const said = new Map<string, number>();
  for (const p of was.slides.flatMap((s) => s.pieces))
    if (p.placeholder?.type === "ftr" && textOf(p) !== "") said.set(textOf(p), (said.get(textOf(p)) ?? 0) + 1);
  return [...said].sort((a, b) => b[1] - a[1])[0]?.[0] ?? "";
}

/** The words that came with the masters and layouts, each with the line of master.md that changes it. */
function stillDrawn(now: DeckModel): string[] {
  const words = wordsOf(now);
  return words.length === 0
    ? []
    : [
        `Still the old deck's, as its masters and layouts draw them on the slides: a new deck's own go on their lines in ${MASTER_MD}, and a line deleted takes them off.`,
        ...words.map((w) => `- {${w.anchor}} on ${w.on}: ${q(w.words)}`),
      ];
}

/** The slides that draw a band, a box, a picture or a ground of their own under their words, which no layout holds. */
const drawnByHand = (was: DeckModel): number =>
  was.slides.filter((s) => s.pieces.some((p) => p.placeholder === null && (p.kind === "picture" || typeof p.fill === "object"))).length;

export function likeTold(name: string, like: string, made: MadeLikeDeck): string {
  const foot = oldFooter(made.was);
  const byHand = drawnByHand(made.was);
  return [
    `Made ${name}, a new deck in the look of ${like}, with no slide yet: each file you write in slides/ makes one.`,
    `Taken from ${like}: ${taken(made.now)}. Left out: ${left(made.was)}.`,
    ...(byHand === 0
      ? []
      : [`${byHand} of its ${plural(made.was.slides.length, "slide")} draw bands, boxes or pictures of their own, which no layout holds: none of those is in the new deck.`]),
    ...(foot === "" ? [] : [`Its slides' footer said ${q(foot)}: write the new one on deck.md's \`footer:\` line.`]),
    ...stillDrawn(made.now),
  ].join("\n");
}
