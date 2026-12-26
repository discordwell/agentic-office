// What a deck holds, slide by slide, as the check compares two of them: pictures, charts, tables, boxes of words, notes,
// comments, animations, links, slide numbers, and whether a slide is hidden.
import type { OpenDocument } from "@agentic-office/contracts";
import { packagePart, packageParts, relationshipsOf } from "../../core/index.ts";
import { titleText } from "../../core/deck-refs/app-props.ts";
import { linkTarget, plainText } from "../../core/pieces/text.ts";
import type { DeckModel, PieceModel, SlideModel, TextBody } from "../../core/pml/index.ts";
import { decodeText } from "../../core/xml/index.ts";
import type { LinkShown } from "./links-apart.ts";
import { mediaSign } from "./media.ts";
import { cut, TITLE, type Holding, type Seat, type Thing, type ThingKind } from "./things.ts";

export interface DeckRead {
  readonly doc: OpenDocument;
  readonly deck: DeckModel;
}

const spaced = (t: string): string => t.replace(/\s+/gu, " ").trim();
/** The words of a text, in one line, without its fields. */
export const bodyWords = (b: TextBody | null): string => spaced((b?.paragraphs ?? []).map(plainText).join(" ").replace(/⟦[^⟧]*⟧|↵/gu, " "));
/** The same line by line, a break typed in a paragraph as the end of one. */
export const bodyLines = (b: TextBody | null): string[] =>
  (b?.paragraphs ?? []).flatMap((p) => plainText(p).replace(/⟦[^⟧]*⟧/gu, " ").split("↵")).map(spaced).filter((l) => l !== "");
/** A piece's own words, in one line. */
export const pieceWords = (p: PieceModel): string => bodyWords(p.text);
/** Pieces with those of their groups. */
export const every = (ps: readonly PieceModel[]): PieceModel[] => ps.flatMap((p) => [p, ...every(p.children)]);

const tableLines = (p: PieceModel): string[] => (p.table?.rows ?? []).flatMap((r) => r.cells.flatMap((c) => bodyLines(c.text)));
/** Every line a slide holds, of its boxes, its tables' cells and its notes. */
export const slideLines = (s: SlideModel): string[] => [...every(s.pieces).flatMap((p) => [...bodyLines(p.text), ...tableLines(p)]), ...bodyLines(s.notes?.body ?? null)];

const tableWords = (p: PieceModel): string[] => (p.table?.rows ?? []).map((r) => spaced(r.cells.map((c) => bodyWords(c.text)).join(" ")));
export const slideWords = (s: SlideModel): string =>
  spaced(every(s.pieces).map((p) => `${bodyWords(p.text)} ${tableWords(p).join(" ")}`).join(" "));

/** 'slide 4 "What the harvest came to"'. */
export function slideName(deck: DeckModel, s: SlideModel): string {
  const title = titleText(s);
  return `slide ${deck.slides.indexOf(s) + 1}${title === null ? "" : ` "${cut(title)}"`}`;
}

type Found = Pick<Thing, "kind" | "same" | "words" | "lines" | "rows" | "seat" | "answers" | "resolved">;
const NUMBER = /^\d{1,3}(?: ?(?:\/|of) ?\d{1,3})?$/u;
const TITLES = /^(?:title|ctrTitle)$/u;
/** What stands at a slide's foot, by its placeholder's type. */
export const FOOT: Readonly<Record<string, ThingKind>> = { sldNum: "page number", ftr: "footer", dt: "date field" };
const KINDS: Readonly<Partial<Record<PieceModel["kind"], ThingKind>>> = {
  chart: "chart",
  smartart: "diagram",
  media: "video",
  ole: "object",
  connector: "shape",
};

/** The share of a slide's height at its head and at its foot where a number that is typed there counts the slides. */
const EDGE = 0.15;
/** Whether a typed number is the slide's: it stands at the slide's head or foot, or says which slide of the deck this is. */
function countsIn(deck: DeckModel, s: SlideModel): (p: PieceModel, words: string) => boolean {
  const own = deck.slides.indexOf(s) + 1;
  return ({ box }, words) => {
    const middle = (box.y + box.h / 2) / deck.size.cy;
    return middle <= EDGE || middle >= 1 - EDGE || Number.parseInt(words, 10) === own;
  };
}

function pieceThing(doc: OpenDocument, p: PieceModel, isCount: (p: PieceModel, words: string) => boolean = () => true): Found | null {
  const words = bodyWords(p.text);
  const foot = FOOT[p.placeholder?.type ?? ""];
  if (foot !== undefined) return { kind: foot, same: "", words: foot === "footer" ? words : "" };
  if (p.kind === "picture") return { kind: "picture", same: mediaSign(doc, p.picture?.media ?? null) || p.name, words: p.alt ?? "" };
  if (p.table !== null) return { kind: "table", same: tableWords(p)[0] ?? "", words: tableWords(p).join(" "), lines: tableLines(p), rows: p.table.rows.map((r) => r.cells.map((c) => bodyWords(c.text)).filter((w) => w !== "")) };
  const kind = KINDS[p.kind];
  if (kind !== undefined) return { kind, same: p.kept?.summary ?? p.geometry ?? "", words: p.kind === "chart" ? (p.alt ?? p.name) : words };
  // A number typed at a slide's foot does what the deck's own slide number does.
  const counts = p.text?.paragraphs.some((x) => x.runs.some((r) => r.kind === "field" && r.type === "slidenum")) === true;
  if ((NUMBER.test(words) && !TITLES.test(p.placeholder?.type ?? "") && isCount(p, words)) || (counts && words === "")) return { kind: "page number", same: "", words: "" };
  if (words !== "") return { kind: "text box", same: words, words, lines: bodyLines(p.text) };
  return p.kind === "shape" && p.placeholder === null ? { kind: "shape", same: p.geometry ?? "", words: "" } : null;
}

const INCH = 914_400;
export const seatOf = ({ placeholder: p, box: { x, y, w, h } }: PieceModel): Seat => ({
  placeholder: p === null ? undefined : TITLES.test(p.type) ? TITLE : `${p.type} ${p.idx}`,
  edges: [x, y, w, h].map((n) => n / INCH),
});

function linksIn(doc: OpenDocument, s: SlideModel, p: PieceModel): Found[] {
  const bodies = [p.text, ...(p.table?.rows ?? []).flatMap((r) => r.cells.map((c) => c.text))];
  return bodies.flatMap((b) =>
    (b?.paragraphs ?? []).flatMap((para) =>
      para.runs.flatMap((r): Found[] => {
        const link = r.kind === "break" || r.kind === "math" ? undefined : r.props.link;
        if (link === undefined) return [];
        return [{ kind: "link", same: linkTarget(doc, s.part, link) ?? "", words: r.kind === "text" ? r.text : "" }];
      }),
    ),
  );
}

/** The links on the slides with their words, which a deck may keep in several pieces one after another. */
export const deckLinks = ({ deck, doc }: DeckRead): LinkShown[] =>
  deck.slides.flatMap((s, k) =>
    every(s.pieces).flatMap((p) => [p.text, ...(p.table?.rows ?? []).flatMap((r) => r.cells.map((c) => c.text))]).flatMap((b) =>
      (b?.paragraphs ?? []).flatMap((para) => {
        const links: { at: string; words: string; to: string }[] = [];
        let before: string | null = null;
        for (const r of para.runs) {
          const to = r.kind === "text" && r.props.link !== undefined ? (linkTarget(doc, s.part, r.props.link) ?? null) : null;
          const last = links.at(-1);
          if (r.kind === "text" && to !== null && to === before && last !== undefined) last.words += r.text;
          else if (r.kind === "text" && to !== null) links.push({ at: `slide ${k + 1}`, words: r.text, to });
          before = to;
        }
        return links;
      }),
    ),
  );

/** A comment's answers, which a deck keeps in it, before its own words. */
const REPLIES = /<(?:\w+:)?replyLst\b[\s\S]*?<\/(?:\w+:)?replyLst>/u;
const REPLY = /<(?:\w+:)?reply\b[\s\S]*?<\/(?:\w+:)?reply>/gu;
const COMMENT = /<(?:\w+:)?(?:text|t)>([^<]*)</gu;
/** The comments on a slide, of either form a deck keeps them in, each with its words. */
function commentsOn(doc: OpenDocument, s: SlideModel): Found[] {
  return relationshipsOf(doc, s.part).flatMap((r): Found[] => {
    const xml = /\/comments?$/iu.test(r.type) && r.part !== null ? packagePart(doc, r.part)?.xml?.text : undefined;
    const each = xml?.match(/<(?:\w+:)?cm\b[\s\S]*?<\/(?:\w+:)?cm>/gu) ?? [];
    const wordsOf = (c: string): string => spaced([...c.matchAll(COMMENT)].map((m) => decodeText(m[1] ?? "")).join(""));
    return each.map((c) => {
      const words = wordsOf(c.replace(REPLIES, ""));
      const answers = [...c.matchAll(REPLY)].map(([reply]) => wordsOf(reply));
      return { kind: "comment", same: words, words, answers, resolved: /^<[^>]*\sstatus="(?:resolved|closed)"/u.test(c) };
    });
  });
}

/** A slide that says its number twice, large and at its foot, has it still with one of them. */
const onceCounted = (things: readonly Found[]): Found[] => {
  const first = things.find((t) => t.kind === "page number");
  return things.filter((t) => t.kind !== "page number" || t === first);
};

function onSlide({ doc, deck }: DeckRead, s: SlideModel): Found[] {
  const pieces = every(s.pieces);
  const notes = bodyWords(s.notes?.body ?? null);
  const plain = (kind: ThingKind): Found => ({ kind, same: "", words: "" });
  const isCount = countsIn(deck, s);
  return [
    ...onceCounted(
      pieces.flatMap((p) => {
        const found = pieceThing(doc, p, isCount);
        return found === null ? [] : [{ ...found, seat: seatOf(p) }];
      }),
    ),
    ...pieces.flatMap((p) => linksIn(doc, s, p)),
    ...commentsOn(doc, s),
    ...(notes === "" ? [] : [{ kind: "speaker notes" as const, same: notes, words: notes, lines: bodyLines(s.notes?.body ?? null) }]),
    ...((s.timing?.effects.length ?? 0) > 0 ? [plain("animation")] : []),
    ...(s.transition === null ? [] : [plain("transition")]),
    ...(s.hidden ? [plain("hiding")] : []),
  ];
}

/** What the layouts and masters draw under every slide: a logo put there is gone from no slide. */
const drawnUnder = ({ deck, doc }: DeckRead): Thing[] =>
  deck.masters
    .flatMap((m) => [...m.shapes, ...m.layouts.flatMap((l) => l.shapes)])
    .flatMap((p) => every([p]))
    .flatMap((p) => pieceThing(doc, p) ?? [])
    .map((t) => ({ ...t, home: "", place: "", beside: [], any: true }));

/** What PowerPoint calls a section that nobody gave a name, which tells a reader nothing. */
const UNNAMED = /^(?:Untitled|Default) Section$/u;

/** `home`: what the old deck calls the slide, for the new deck's holding. */
export function deckHolding(read: DeckRead, home: (s: SlideModel) => string): Holding {
  const { deck, doc } = read;
  const whole = (kind: ThingKind, words: string): Thing => ({ kind, home: "the deck", same: words, words, place: "", beside: [] });
  return {
    things: [
      ...deck.slides.flatMap((s) => onSlide(read, s).map((t): Thing => ({ ...t, home: home(s), place: "", beside: [] }))),
      ...deck.sections.flatMap(({ name }) => (UNNAMED.test(name) ? [] : [whole("section", name)])),
      ...(deck.macros ? [whole("macros", "")] : []),
      ...packageParts(doc).filter((p) => /^\/ppt\/embeddings\/.*signature/iu.test(p.name)).map(() => whole("signature", "")),
    ],
    also: drawnUnder(read),
    stands: () => true,
  };
}
