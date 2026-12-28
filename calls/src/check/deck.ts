// What a deck still holds that a person would want to know before it leaves the house: comments, slides, notes and boxes
// that nobody sees in the show, places nobody has filled in, and what any Office file holds beside.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts, partXml } from "@agentic-office/service/core";
import type { DeckLine, DeckReading } from "../deck/types.ts";
import { openIn, openingsHeld, type Opening } from "./marks.ts";
import { counted, insideHeld, leftHeld, nameHeld, pathsHeld, propertiesHeld, short, type LineAt } from "./office.ts";
import type { Held } from "./types.ts";

type Hidden = Extract<Held, { kind: "hidden" }>;

function commentsHeld(lines: readonly DeckLine[]): Held[] {
  return lines.flatMap((l) =>
    (l.comments ?? []).map((c): Held => {
      const more = c.answers.length === 0 ? "" : `, with ${counted(c.answers.length, "answer")}`;
      return { kind: "comment", author: c.author, date: c.date, text: c.text, settled: c.settled, answers: c.answers.map(({ author, date, text }) => ({ author, date, text })), count: 1, lines: [l.line], said: `A comment by ${c.author === "" ? "nobody named" : c.author} on slide ${l.slide} is ${c.settled ? "settled" : "open"}${more}: "${short(c.text)}".` };
    }),
  );
}

/** A line's words without what ao writes before them, a box's place, a paragraph's bullet and what a picture's description begins with. */
const wordsOf = (l: DeckLine): string => (l.kind === "alt" ? l.text.replace(/^\s*alt:\s*/u, "") : l.kind === "box" ? l.text.replace(/^[^:]*(?::\s*|$)/u, "") : l.text.replace(/^\s*(?:•|\d+[.)])\s+/u, ""));

/** Slides and boxes that the show leaves out, and the notes for its speaker. */
export function hiddenIn(deck: DeckReading, shapes: ReadonlySet<string>): Hidden[] {
  const { slides, size } = deck.facts;
  const under = (box: DeckLine): string => short([wordsOf(box), ...deck.lines.filter((l) => l.under === box.line).map(wordsOf)].filter((t) => t.trim() !== "").join(" "));
  const hidden = slides.filter((s) => s.hidden).map((s): Hidden => ({ kind: "hidden", what: "slide", text: s.title ?? "", count: 1, lines: [s.line], said: `Slide ${s.slide} is hidden${s.title === null ? "" : `: "${short(s.title)}"`}.` }));
  const notes = slides.flatMap((s): Hidden[] => {
    const own = deck.lines.filter((l) => l.slide === s.slide && l.part === "notes" && l.kind !== "notes");
    const text = own.map(wordsOf).filter((t) => t.trim() !== "").join("\n");
    return text === "" ? [] : [{ kind: "hidden", what: "notes", text, count: 1, lines: own.map((l) => l.line), said: `Slide ${s.slide} has notes for its speaker: "${short(text)}".` }];
  });
  const boxes = deck.lines.flatMap((l): Hidden[] => {
    if (l.kind !== "box" || l.part !== "slide") return [];
    const off = l.box !== null && (l.box[0] + l.box[2] <= 0 || l.box[1] + l.box[3] <= 0 || l.box[0] >= size.width || l.box[1] >= size.height);
    const unseen = shapes.has(`${l.slideId} ${l.shape}`);
    if (!off && !unseen) return [];
    const text = under(l);
    return [{ kind: "hidden", what: "shape", text, count: 1, lines: [l.line], said: `A box on slide ${l.slide} ${unseen ? "is hidden" : "stands beside the slide, where the show does not reach"}${text === "" ? "" : `: "${text}"`}.` }];
  });
  return [...hidden, ...notes, ...boxes];
}

const xmlOf = (doc: OpenDocument, part: string): string => {
  const read = partXml(doc, part);
  return read?.ok === true ? read.xml.text : "";
};

/** The people whom the deck lists for their comments, whether these still stand or not. */
const peopleOf = (doc: OpenDocument): string[] => [
  ...new Set(packageParts(doc).flatMap(({ name }) => (/\/(?:commentAuthors|authors)\.xml$/u.test(name) ? [...xmlOf(doc, name).matchAll(/<\w+:(?:cmAuthor|author)\b[^>]*?\bname="([^"]*)"/gu)].map((m) => m[1] ?? "") : []))),
];

/** The shapes marked as hidden (p:cNvPr's hidden), by their slide's id and their own. `slides`: each slide's part. */
export function unseenShapes(doc: OpenDocument, slides: ReadonlyMap<string, number>): ReadonlySet<string> {
  return new Set([...slides].flatMap(([part, id]) => [...xmlOf(doc, part).matchAll(/<p:cNvPr\b([^>]*)>/gu)].flatMap((m) => (/\bhidden="(?:1|true)"/u.test(m[1] ?? "") ? [`${id} ${/\bid="(\d+)"/u.exec(m[1] ?? "")?.[1] ?? ""}`] : []))));
}

/** An empty placeholder shows its prompt to who edits the deck, "Click to add title". */
const EMPTY = /^(title|subtitle|body|content|text|picture|table|chart)\b[^:]*:\s*$/iu;

export function deckHolds(doc: OpenDocument, deck: DeckReading, slides: ReadonlyMap<string, number>): Held[] {
  const lineAt: LineAt = (part) => {
    const id = slides.get(part);
    return deck.facts.slides.find((s) => s.slideId === id)?.line ?? null;
  };
  const comments = commentsHeld(deck.lines);
  const known = new Set(comments.flatMap((h) => ("answers" in h ? [h.author, ...h.answers.map((a) => a.author)] : [])));
  const open = deck.lines.flatMap((l): Opening[] => {
    if (l.kind === "slide" || l.kind === "chart" || l.kind === "notes") return [];
    const empty = l.kind === "box" && l.part === "slide" && !deck.lines.some((x) => x.under === l.line && x.kind !== "alt") ? EMPTY.exec(l.text)?.[1] : undefined;
    return empty === undefined ? openIn(wordsOf(l), l.line) : [{ name: empty, place: "field", mark: "", line: l.line }];
  });
  return [
    ...comments,
    ...openingsHeld(open),
    ...hiddenIn(deck, unseenShapes(doc, slides)),
    ...propertiesHeld(doc),
    ...peopleOf(doc).filter((name) => name !== "" && !known.has(name)).map((name) => nameHeld(name, "person", "in its list of people who commented")),
    ...pathsHeld(doc, lineAt),
    ...insideHeld(doc, lineAt),
    ...leftHeld(doc, lineAt),
  ];
}
