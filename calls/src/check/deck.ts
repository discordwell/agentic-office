// What a deck still holds that a person would want to know before it leaves the house: comments, slides, notes and boxes
// that nobody sees in the show, places nobody has filled in, and what any Office file holds beside.
import type { InlineToken, OpenDocument } from "@agentic-office/contracts";
import { parseInline } from "@agentic-office/contracts/marks";
import { decodeAttribute, packageParts, partXml } from "@agentic-office/service/core";
import type { DeckLine, DeckReading } from "../deck/types.ts";
import { shapeAt, type HintAt } from "../hints.ts";
import { chartBooksHeld } from "./chart-books.ts";
import { commentAuthors } from "./deck-comments.ts";
import { openIn, openingsHeld, type Opening } from "./marks.ts";
import { counted, hintsHeld, insideHeld, leftHeld, nameHeld, pathsHeld, propertiesHeld, short, type LineAt } from "./office.ts";
import type { Held } from "./types.ts";

type Hidden = Extract<Held, { kind: "hidden" }>;

function commentsHeld(deck: DeckReading): Held[] {
  return deck.lines.flatMap((l) =>
    (l.comments ?? []).map((c): Held => {
      const more = c.answers.length === 0 ? "" : `, with ${counted(c.answers.length, "answer")}`;
      return { kind: "comment", author: c.author, date: c.date, text: c.text, settled: c.settled, answers: c.answers.map(({ author, date, text }) => ({ author, date, text })), count: 1, lines: [l.line], said: `A comment by ${c.author === "" ? "nobody named" : c.author} on slide ${l.slide} is ${c.settled ? "settled" : "open"}${more}: "${short(c.text)}".` };
    }),
  );
}

/** A line's words without what ao writes before them, a box's place, a paragraph's bullet and what a picture's description begins with. */
const wordsOf = (l: DeckLine): string => (l.kind === "alt" ? l.text.replace(/^\s*alt:\s*/u, "") : l.kind === "box" ? l.text.replace(/^[^:]*(?::\s*|$)/u, "") : l.text.replace(/^\s*(?:•|\d+[.)])\s+/u, ""));

/** What a reader sees of a line's words, through links and bold, with a gap for a field. */
const seenOf = (tokens: readonly InlineToken[]): string => tokens.map((t) => (t.t === "link" ? seenOf(t.children) : t.t === "text" ? t.text : "\uFFFC")).join("");

interface ShapesUnseen {
  /** Marked as hidden (p:cNvPr's hidden), by their slide's id and their own. */
  readonly hidden: ReadonlySet<string>;
  /** Those that come in from beside the slide by a path of their own. */
  readonly moved: ReadonlySet<string>;
}
/** Whether what is so long from there lies wholly past an edge of the slide; a line on the edge, of no width, shows half its stroke. */
const isPast = (from: number, long: number, room: number): boolean => (long === 0 ? from < 0 || from > room : from + long <= 0 || from >= room);

/** Slides and boxes that the show leaves out, and the notes for its speaker. */
export function hiddenIn(deck: DeckReading, shapes: ShapesUnseen): Hidden[] {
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
    const key = `${l.slideId} ${l.shape}`;
    const off = l.box !== null && !shapes.moved.has(key) && (isPast(l.box[0], l.box[2], size.width) || isPast(l.box[1], l.box[3], size.height));
    const unseen = shapes.hidden.has(key);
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

/** The shapes that do not show, and those that a motion path brings in. `slides`: each slide's part. */
export function unseenShapes(doc: OpenDocument, slides: ReadonlyMap<string, number>): ShapesUnseen {
  const each = (of: RegExp): Set<string> => new Set([...slides].flatMap(([part, id]) => [...xmlOf(doc, part).matchAll(of)].map((m) => `${id} ${m[1] ?? ""}`)));
  const hidden = [...slides].flatMap(([part, id]) => [...xmlOf(doc, part).matchAll(/<p:cNvPr\b([^>]*)>/gu)].flatMap((m) => (/\bhidden="(?:1|true)"/u.test(m[1] ?? "") ? [`${id} ${/\bid="(\d+)"/u.exec(m[1] ?? "")?.[1] ?? ""}`] : [])));
  return { hidden: new Set(hidden), moved: each(/<p:animMotion\b[^>]*>(?:(?!<\/p:animMotion>).)*?<p:spTgt\b[^>]*\bspid="(\d+)"/gsu) };
}

/** Who changed the deck and when, as PowerPoint keeps it for those who work on it together. */
function historyHeld(doc: OpenDocument): Held[] {
  const all = packageParts(doc).filter((p) => /\/changesInfos\/[^/]+\.xml$/u.test(p.name)).map((p) => xmlOf(doc, p.name));
  if (all.length === 0) return [];
  const people = [...new Set(all.flatMap((xml) => [...xml.matchAll(/<(?:\w+:)?chgInfo\b[^>]*?\bname="([^"]*)"|\buserName="([^"]*)"/gu)].map((m) => decodeAttribute(m[1] ?? m[2] ?? ""))))].filter((x) => x !== "").join(", ");
  return [{ kind: "left_in_file", text: people, in: "its history of changes", count: 1, lines: [], said: `It keeps a history of its changes${people === "" ? "" : ` by ${people}`}.` }];
}

/** An empty placeholder shows its prompt to who edits the deck, "Click to add title". */
const EMPTY = /^(title|subtitle|body|content|text|picture|table|chart)\b[^:]*:\s*$/iu;

/** The line of the box or, where it is in none, of the slide that a place of a slide's part or of its notes is on. */
export function deckLineAt(doc: OpenDocument, slides: readonly { readonly key: number; readonly part: string }[], lines: readonly DeckLine[]): (h: HintAt) => string | null {
  const ids = new Map(slides.map((s) => [s.part, s.key] as const));
  return (h) => {
    const id = ids.get(h.part);
    const shape = id === undefined ? null : shapeAt(doc, h);
    const on = id === undefined ? [] : lines.filter((l) => l.slideId === id);
    return (on.find((l) => l.kind === "box" && l.shape === shape) ?? on.find((l) => l.kind === "slide"))?.line ?? null;
  };
}

export function deckHolds(doc: OpenDocument, deck: DeckReading, slides: ReadonlyMap<string, number>): Held[] {
  const lineAt: LineAt = (part) => {
    const id = slides.get(part);
    return deck.facts.slides.find((s) => s.slideId === id)?.line ?? null;
  };
  const comments = commentsHeld(deck);
  const known = new Set(comments.flatMap((h) => ("answers" in h ? [h.author, ...h.answers.map((a) => a.author)] : [])));
  const open = deck.lines.flatMap((l): Opening[] => {
    if (l.kind === "slide" || l.kind === "chart" || l.kind === "notes") return [];
    const empty = l.kind === "box" && l.part === "slide" && !deck.lines.some((x) => x.under === l.line && x.kind !== "alt") ? EMPTY.exec(l.text)?.[1] : undefined;
    return empty === undefined ? openIn(seenOf(parseInline(wordsOf(l)).tokens), l.line) : [{ name: empty, place: "field", mark: "", sure: true, line: l.line }];
  });
  return [
    ...comments,
    ...openingsHeld(open),
    ...hiddenIn(deck, unseenShapes(doc, slides)),
    ...hintsHeld(doc, deckLineAt(doc, [...slides].map(([part, key]) => ({ part, key })), deck.lines)),
    ...propertiesHeld(doc),
    ...commentAuthors(doc).filter((name) => !known.has(name)).map((name) => nameHeld(name, "person", "in its list of people who commented")),
    ...pathsHeld(doc, lineAt),
    ...insideHeld(doc, lineAt),
    ...leftHeld(doc, lineAt),
    ...historyHeld(doc),
    ...chartBooksHeld(doc, lineAt),
  ];
}
