// Words of a slide written anew that lost the look the words before them had of their own: a script that sets a shape's
// or a cell's whole text drops its runs, and the new words show in the size, colour and face of the layout. A deck
// whose other words gave up their own looks too was restyled, and nothing is said; nor where the words before were a label
// in a look of its own, "Withheld" in white on black, that gave way to what it had covered.
import type { OpenDocument } from "@agentic-office/contracts";
import { partXml } from "../../core/index.ts";
import { effectivePara, effectiveRun, type DeckModel, type PieceModel, type SlideModel, type TextAt, type TextBody } from "../../core/pml/index.ts";
import { bodyWords, slideName } from "./deck-things.ts";
import { cut, some, type Finding } from "./things.ts";

/** Pieces whose words stand and that gave up their own look, from which the deck was restyled. */
const RESTYLED = 2;
/** What a slide's foot holds is the deck's own to set. */
const FOOT: ReadonlySet<string> = new Set(["sldNum", "ftr", "dt"]);
/** How far a piece that had its words written anew was moved at most, in EMU; a program numbers the pieces it saves anew. */
const MOVED = 914_400;
/** Sizes less than this apart look alike. */
export const SAME_PT = 0.5;

export interface Held {
  readonly key: string;
  readonly box: PieceModel["box"];
  readonly at: TextAt;
  readonly words: string;
  readonly body: TextBody;
  /** What fills the piece or the cell. */
  readonly fill: string;
}

/** The texts of a slide's pieces and of its tables' cells, each under what names it in both decks. */
function heldIn(pieces: readonly PieceModel[], path: readonly number[] = []): Held[] {
  return pieces.flatMap((p, i): Held[] => {
    if (FOOT.has(p.placeholder?.type ?? "")) return [];
    const here = [...path, i];
    const size = `${p.table?.rows.length ?? 0} ${p.table?.cols.length ?? 0}`;
    const one = (body: TextBody | null, at: TextAt, key: string, fill: PieceModel["fill"]): Held[] =>
      body === null || bodyWords(body) === "" ? [] : [{ key, box: p.box, at, words: bodyWords(body), body, fill: JSON.stringify(fill) }];
    return [
      ...one(p.text, { piece: here }, `${p.fileId} ${p.kind}`, p.fill),
      ...(p.table?.rows ?? []).flatMap((r, row) => r.cells.flatMap((c, col) => one(c.text, { piece: here, cell: [row, col] }, `${p.fileId} table ${size} ${row} ${col}`, c.fill))),
      ...heldIn(p.children, here),
    ];
  });
}

export interface Look {
  readonly said: string;
  readonly sizePt: number;
  readonly face: string;
  readonly rest: string;
  /** Whether its first words have a size, a colour, a face or bold of their own. */
  readonly own: boolean;
  /** How many of its words' runs are bold: all of them, some or none. */
  readonly heavy: "all" | "some" | "none";
}

function heavyIn(deck: DeckModel, slide: SlideModel, { at, body }: Held): Look["heavy"] {
  const bold = body.paragraphs.flatMap((para, k) => para.runs.flatMap((r, n) => (r.kind !== "text" || r.text.trim() === "" ? [] : [effectiveRun(deck, slide, at, k, n).bold])));
  return bold.every(Boolean) ? "all" : bold.some(Boolean) ? "some" : "none";
}

/** How the first words of a paragraph show, bold only where all of it is: a few bold words may lead any line. Null where it has none. */
export function paraLook(deck: DeckModel, slide: SlideModel, { at, body }: Pick<Held, "at" | "body">, k: number): Omit<Look, "heavy"> | null {
  const n = body.paragraphs[k]?.runs.findIndex((r) => r.kind === "text" && r.text.trim() !== "") ?? -1;
  const r = body.paragraphs[k]?.runs[n];
  if (r?.kind !== "text") return null;
  const { face, sizePt, color } = effectiveRun(deck, slide, at, k, n);
  const bold = body.paragraphs[k]?.runs.every((x, i) => x.kind !== "text" || x.text.trim() === "" || effectiveRun(deck, slide, at, k, i).bold) === true;
  const { size, font, color: ink, bold: heavy } = r.props;
  const rest = `${face}${bold ? " bold" : ""} #${color.rgb}`;
  return { said: `${face} ${sizePt}${bold ? " bold" : ""} in #${color.rgb}`, sizePt, face, rest, own: [size, font, ink, heavy].some((x) => x !== undefined) };
}

function lookOf(deck: DeckModel, slide: SlideModel, held: Held): Look | null {
  for (const k of held.body.paragraphs.keys()) {
    const look = paraLook(deck, slide, held, k);
    if (look !== null) return { ...look, heavy: heavyIn(deck, slide, held) };
  }
  return null;
}

interface Lost {
  readonly at: string;
  readonly words: string;
  readonly was: string;
  readonly now: string;
}

/** A text of a slide, as it was and as it is. */
export interface Both {
  readonly slide: SlideModel;
  readonly from: SlideModel;
  readonly was: Held;
  readonly now: Held;
}

/** The texts of two decks that stand in the same piece or cell. `before`: the old deck's slide each of the new one's is; undefined for a new slide. */
export const inBoth = (now: DeckModel, before: (s: SlideModel) => SlideModel | undefined): Both[] =>
  now.slides.flatMap((slide) => {
    const from = before(slide);
    if (from === undefined) return [];
    const had = Map.groupBy(heldIn(from.pieces), (h) => h.key);
    return heldIn(slide.pieces).flatMap((h): Both[] => {
      const [o, another] = had.get(h.key) ?? [];
      return o === undefined || another !== undefined || Math.hypot(o.box.x - h.box.x, o.box.y - h.box.y) > MOVED ? [] : [{ slide, from, was: o, now: h }];
    });
  });

/** Whether any words of a text have a colour of their own behind them. */
const isMarked = (doc: OpenDocument, { body }: Held): boolean =>
  body.paragraphs.some((para) =>
    para.runs.some((r) => {
      const read = r.kind === "text" ? partXml(doc, r.src.part) : undefined;
      return read?.ok === true && /<a:highlight\b/u.test(read.xml.text.slice(r.src.from, r.src.to));
    }),
  );

/** Whether other words took the place of a label, with a colour of its own behind it or in a box or a cell of another fill, whose look is not theirs to have. */
export const wasLabel = (old: OpenDocument, now: OpenDocument, t: Both): boolean =>
  t.was.words !== t.now.words && (t.was.fill !== t.now.fill || (isMarked(old, t.was) && !isMarked(now, t.now)));

/** Whether new words kept the look of those before them but for their bold, which a script that sets size and colour anew leaves out. */
const boldLost = (a: Look, b: Look): boolean => a.heavy === "all" && b.heavy === "none" && Math.abs(a.sizePt - b.sizePt) < SAME_PT && a.rest.replace(" bold", "") === b.rest;

/** Letters that a slide sets in the typeface it has for their script, whatever the others are set in. */
const APART = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}\p{Script=Arabic}\p{Script=Hebrew}\p{Script=Thai}\p{Script=Devanagari}]/u;
/** Whether new words look as those before them but for their typeface, as a title translated into Japanese does. */
const inOwnScript = (a: Look, b: Look, was: Held, now: Held): boolean =>
  APART.test(was.words) !== APART.test(now.words) && Math.abs(a.sizePt - b.sizePt) < SAME_PT && a.rest.slice(a.face.length) === b.rest.slice(b.face.length);

const lineWords = ({ body }: Held): string[] => body.paragraphs.map((p) => bodyWords({ ...body, paragraphs: [p] })).filter((w) => w !== "");
/** Whether a text's first line was put in before the one that was the first and stands there still. */
function isPutBefore(was: Held, now: Held): boolean {
  const [[first], lines] = [lineWords(was), lineWords(now)];
  return first !== undefined && lines[0] !== first && lines.includes(first);
}

/** How a text's first words showed and show, where they had a look of their own and have none now, or lost its bold alone. */
export function ownLookLost(old: DeckModel, now: DeckModel, { slide, from, was, now: h }: Both): { readonly was: string; readonly now: string } | null {
  const [a, b] = [lookOf(old, from, was), lookOf(now, slide, h)];
  if (a === null || b === null || !a.own || isPutBefore(was, h) || inOwnScript(a, b, was, h)) return null;
  if (boldLost(a, b)) return { was: a.said, now: b.said };
  if (b.own || (Math.abs(a.sizePt - b.sizePt) < SAME_PT && a.rest === b.rest)) return null;
  return { was: a.said, now: b.said };
}

const SIDES: Readonly<Record<string, string>> = { ctr: "in the middle", r: "at the right" };
/** The first paragraph with words, and where these stand; "" for the left. */
function sideOf(deck: DeckModel, slide: SlideModel, { at, body }: Held): { readonly side: string; readonly own: boolean } {
  const k = body.paragraphs.findIndex((para) => para.runs.some((r) => r.kind === "text" && r.text.trim() !== ""));
  const { align, rtl } = effectivePara(deck, slide, at, Math.max(k, 0));
  return { side: rtl ? "" : (SIDES[align] ?? ""), own: body.paragraphs[k]?.props.align !== undefined };
}
/** Where words written anew stood that stand at the left now, as nothing says; null where they stand as they did. */
function sideLost(old: DeckModel, now: DeckModel, { slide, from, was, now: h }: Both): string | null {
  const [a, b] = [sideOf(old, from, was), sideOf(now, slide, h)];
  return a.side === "" || b.side !== "" || b.own ? null : a.side;
}

export function lostLooks(old: DeckModel, now: DeckModel, texts: readonly Both[]): Finding[] {
  let restyled = 0;
  /** Whether the slide had the same words in that look before: a job that is done now shows "Done" as the others that were. */
  const isAsOthers = (t: Both, look: string): boolean => texts.some((o) => o !== t && o.slide === t.slide && o.was.words === t.now.words && lookOf(old, o.from, o.was)?.said === look);
  const lost = texts.flatMap((t): Lost[] => {
    const [own, side] = [ownLookLost(old, now, t), sideLost(old, now, t)];
    const looks = own !== null && isAsOthers(t, own.now) ? null : own;
    if (looks === null && side === null) return [];
    if (t.was.words === t.now.words) {
      restyled += 1;
      return [];
    }
    const [was, is] = side === null ? ["", ""] : [side, "at the left"];
    const both = (look: string | undefined, where: string): string => [...(look === undefined ? [] : [`in ${look}`]), ...(where === "" ? [] : [where])].join(", ");
    return [{ at: slideName(now, t.slide), words: t.now.words, was: both(looks?.was, was), now: both(looks?.now, is) }];
  });
  if (restyled >= RESTYLED) return [];
  return [...Map.groupBy(lost, (l) => `${l.at}|${l.was}|${l.now}`).values()].flatMap((ls): Finding[] => {
    const [l] = ls;
    if (l === undefined) return [];
    const one = ls.length === 1;
    return [{
      key: `look lost ${l.at} ${ls.map((x) => x.words.slice(0, 40)).join("|")}`,
      at: l.at,
      seen: `${some(ls.map((x) => `"${cut(x.words, 32)}"`))} ${one ? "shows" : "show"} ${l.now}, where the words before ${one ? "it" : "them"} showed ${l.was}`,
      fix: `Give ${one ? "it" : "them"} that ${l.now === "at the left" ? "place" : "look"}: write new words into the run that is there, not over the whole text`,
      rank: 2,
    }];
  });
}
