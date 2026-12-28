// What ao new --like says of the deck it made: what came of the other deck's look, what of that deck was left out, and
// the words and pictures its masters and layouts draw on every slide, which may not be true of the new deck, each with
// the line that changes it.
import type { MadeLikeDeck } from "@agentic-office/service/core";
import { hasText, masterPieces, plainText } from "@agentic-office/service/core/pieces";
import type { DeckModel, PieceModel, SlideModel } from "@agentic-office/service/core/pml";
import { q } from "@agentic-office/deck/change";
import { picturesOf } from "@agentic-office/deck/master-pictures";
import { inches } from "@agentic-office/deck/master-room";
import { MASTER_MD, wordsOf } from "@agentic-office/deck/master-words";
import { boxSaid } from "@agentic-office/deck/say-inches";

const plural = (n: number, one: string, many = `${one}s`): string => `${n} ${n === 1 ? one : many}`;
const listed = (xs: readonly string[]): string =>
  xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`;

const wide = (emu: number): string => (emu / 914_400).toFixed(2);

function taken(now: DeckModel): string {
  const layouts = now.masters.reduce((n, m) => n + m.layouts.length, 0);
  const pictures = now.masters.flatMap((m) => [m.shapes, ...m.layouts.map((l) => l.shapes)]).flat(2);
  const n = pictures.filter((p) => p.kind === "picture").length;
  return listed([
    `slides of ${wide(now.size.cx)} × ${wide(now.size.cy)} in`,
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
function oldFooter({ was, forms }: MadeLikeDeck): string {
  const said = new Map<string, number>();
  for (const p of was.slides.flatMap((s) => s.pieces))
    if (p.placeholder?.type === "ftr" && textOf(p) !== "") said.set(textOf(p), (said.get(textOf(p)) ?? 0) + 1);
  return [...said].sort((a, b) => b[1] - a[1])[0]?.[0] ?? forms.foot;
}

/** What came with the masters and layouts that is of the old deck, each with the line of master.md that changes it. */
function stillDrawn(now: DeckModel): string[] {
  const alt = (words: string): string => (words === "" ? "" : `, alt ${q(words)}`);
  const lines = [
    ...wordsOf(now).map((w) => `- {${w.anchor}} on ${w.on}: ${q(w.words)}`),
    ...masterPieces(now).flatMap(({ anchor, piece: p }) => (p.kind === "picture" ? [`- {${anchor}} on the master: picture ${q(p.name)}${alt(p.alt ?? "")}`] : [])),
    ...picturesOf(now).map((p) => `- {${p.anchor}} on ${p.on}: ${p.said}${alt(p.alt)}`),
  ];
  return lines.length === 0
    ? []
    : [
        `Still the old deck's, as its masters and layouts draw them on the slides: a new deck's own go on their lines in ${MASTER_MD}, and a line deleted takes them off.`,
        ...lines,
      ];
}

type Form = MadeLikeDeck["forms"]["forms"][number];
const PARTS: Readonly<Record<string, string>> = { count: "a number", stat: "stat", heading: "heading", text: "text" };

/** The kinds of slide the old deck has, each a layout now, and what the cards of those with some hold. */
function forms({ forms: f, cards }: MadeLikeDeck, dimmed: ReadonlySet<number>): string[] {
  const made = f.forms.filter((x) => f.made.has(x.name));
  if (made.length === 0) return [];
  const names = made.map((x) => `${q(x.name)} (${x.slides.map((i) => i + 1).join(", ")})`);
  const pieces = made.flatMap((x) => {
    const c = cards.get(x.name);
    return c === undefined ? [] : [`${q(x.name)} ${c.count} of ${listed(c.parts.map((r) => PARTS[r] ?? r))}${c.column ? ", one under the other" : ""}`];
  });
  // Cards whose words are in two colours on a slide that dims some of its pieces.
  const twoInks = (u: Form["read"]["units"]): boolean => u?.units[0]?.some((s, k) => new Set(u.units.map((x) => x[k]?.look?.rgb ?? s.look?.rgb)).size > 1) === true;
  const dims = made.filter((x) => dimmed.has(x.read.index) && twoInks(x.read.units)).map((x) => q(x.name));
  const kinds = [...(made.some((x) => x.read.tables.length > 0) ? ["table"] : []), ...(made.some((x) => x.read.charts.length > 0) ? ["chart"] : [])];
  return [
    `Its look stood on its slides, so each kind of slide it has is a layout here (its slides in brackets): ${names.join(" · ")}.`,
    ...(pieces.length === 0 ? [] : [`\`content: pieces\` on these comes out drawn as its own cards, in any number: ${pieces.join(" · ")}.`]),
    ...(dims.length === 0 ? [] : [`On ${listed(dims)} it lights the one a slide is about and dims the rest: \`tone: accent\` on that one does the same here, and with no tone all are lit.`]),
    ...(kinds.length === 0 ? [] : [`A new ${kinds.join(" or ")} takes the look of its own.`]),
  ];
}

/** The colours one of its slides alone drew, which the layout made of that slide has not. */
const lone = ({ forms: f }: MadeLikeDeck, like: string): string[] =>
  f.lone.map((c) => `Not taken: ${c.rgb}, which slide ${c.slide + 1} alone shows and no other colour of ${like} is near; layout ${q(c.form)} has ${c.instead} there.`);

/** The small pictures of its first and last slide, which no layout has. */
function small({ forms: f }: MadeLikeDeck): string[] {
  if (f.small.length === 0) return [];
  const each = f.small.map((s) => `on slide ${s.index + 1} at ${boxSaid(inches(s.box))}${(s.piece.alt ?? "") === "" ? "" : ` (${q(s.piece.alt ?? "")})`}`);
  return [`Not taken, as a logo or a mark of its subject may be: the picture${each.length === 1 ? "" : "s"} ${each.join(", ")}.`];
}

/**
 * `turned`: how many of the pictures it took were in print colours and are in screen colours in the new deck; `dimmed`:
 * its slides, from 0, that dim some of their pieces.
 */
export function likeTold(name: string, like: string, made: MadeLikeDeck, { turned, dimmed }: { readonly turned: number; readonly dimmed: ReadonlySet<number> }): string {
  const foot = oldFooter(made);
  return [
    `Made ${name}, a new deck in the look of ${like}, with no slide yet: each file you write in slides/ makes one.`,
    `Taken from ${like}: ${taken(made.now)}. Left out: ${left(made.was)}.`,
    ...(turned === 0 ? [] : [`${turned === 1 ? "One of those pictures was" : `${turned} of those pictures were`} in print colours (CMYK), which programs show differently: here ${turned === 1 ? "it is" : "they are"} in the screen colours of ${turned === 1 ? "its" : "their"} own profile.`]),
    ...forms(made, dimmed),
    ...lone(made, like),
    ...small(made),
    ...(foot === "" ? [] : [`Its slides' footer said ${q(foot)}: write the new one on deck.md's \`footer:\` line.`]),
    ...stillDrawn(made.now),
  ].join("\n");
}
