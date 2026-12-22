// A new connector written as a line with no anchor, `arrow from {a} to {b}`, `line from {a} bottom to {b} · dashed: Yes`:
// drawn between the two pieces, glued to both (deck.shapes `connector`), its words beside it. A piece is named by its
// anchor, or by its words in quotes, as a new one of the same save is, whose anchor the save gives once it is made.
import { matchText } from "@agentic-office/contracts/marks";
import { allPieces, arrowOf, type ArrowEnd, type PieceNode } from "@agentic-office/service/ao/deck";
import { allDrawnAs, headsOf } from "./arrow-words.ts";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { isMeasured } from "./facts.ts";
import { pieceKey, pieceToken } from "./new-piece.ts";

export interface ArrowCtx {
  readonly file: string;
  readonly slide: string;
  /** The new slide's file the slide's token stands for; null on one that exists. */
  readonly after: string | null;
  /** The pieces the slide's lines name, new ones among them. */
  readonly pieces: readonly PieceNode[];
}

/** An end as deck.shapes takes it, the key of the new piece it waits for, and how the receipt names it. */
export interface EndAsked {
  readonly wire: { readonly anchor: string; readonly side?: string };
  readonly key: string | null;
  readonly said: string;
}

const plain = (s: string): string => s.replace(/\*+/gu, "").replace(/[\s↵⍽]+/gu, " ").trim().toLowerCase();
const wordsOf = (p: PieceNode): string =>
  plain([p.text ?? "", ...p.paras.map((x) => x.text)].filter((t) => t !== "").join(" "));
const nameOf = (p: PieceNode): string => (p.anchor === null ? `line ${p.line}` : `{${p.anchor}}`);

/** The piece of the slide's lines that holds these words, or why none does. */
function worded(pieces: readonly PieceNode[], words: string): PieceNode | string {
  const all = allPieces(pieces).filter((p) => p.kind !== "arrow" && wordsOf(p) !== "");
  const is = plain(words);
  const [same, start] = [all.filter((p) => wordsOf(p) === is), all.filter((p) => is !== "" && wordsOf(p).startsWith(is))];
  const found = same.length > 0 ? same : start;
  if (found.length === 1 && found[0] !== undefined) return found[0];
  return found.length === 0
    ? `no piece of this slide holds the words ${q(words)}: name it by its anchor, \`{a1b2c3}\`, or by its words as its line has them`
    : `${found.length} pieces of this slide hold the words ${q(words)}, ${found.map(nameOf).join(" and ")}: name the one by its anchor`;
}

/** The piece an end names, for the op, or why it names none. */
export function endAsked(c: Pick<ArrowCtx, "file" | "pieces">, e: ArrowEnd): EndAsked | string {
  const p =
    e.anchor === null
      ? worded(c.pieces, e.words ?? "")
      : (allPieces(c.pieces).find((x) => (x.anchor ?? x.called) === e.anchor) ??
        `{${e.anchor}} is no piece on this slide's lines: an arrow joins two pieces of its own slide that stay`);
  if (typeof p === "string") return p;
  const side = e.side === null ? {} : { side: e.side };
  if (p.anchor !== null) return { wire: { anchor: p.anchor, ...side }, key: null, said: `{${p.anchor}}` };
  const key = pieceKey(c.file, p.line);
  return { wire: { anchor: pieceToken(key), ...side }, key, said: q(matchText(p.text ?? p.paras[0]?.text ?? "").trim()) };
}

/** The words of a `pieces` item that stand on its piece, by the keys of its lines. */
const SAID: ReadonlySet<string> = new Set(["label", "stat", "heading", "text"]);

/** Whether an end is named by the words of an item a `pieces` line of the slide makes, whose piece stands after the save. */
const composed = (c: Pick<ArrowCtx, "pieces">, e: ArrowEnd): boolean =>
  e.words !== null &&
  plain(e.words) !== "" &&
  c.pieces.some((p) =>
    p.items.some((i) => plain(i.fields.filter((f) => SAID.has(f.key)).map((f) => f.value).join(" ")).startsWith(plain(e.words ?? ""))),
  );

const FORM = "write `arrow from {a1b2c3} to {d4e5f6}`, each piece by its anchor, or a new one by its words in quotes";

/** The op a new connector's line asks, or null with why it is not written. */
export function newArrow(c: ArrowCtx, p: PieceNode, at: At, problems: Problem[]): Change[] {
  const no = (why: string): Change[] => {
    problems.push({ at, why });
    return [];
  };
  const name = arrowOf(p.label);
  if (name === null) return no(`${q(p.label)} names no two pieces: ${FORM}`);
  if (name.from === null || name.to === null) return no(`a new ${name.kind} joins two pieces, and this line names one: ${FORM}`);
  const [from, to] = [endAsked(c, name.from), endAsked(c, name.to)];
  if (typeof from === "string" || typeof to === "string") {
    const ends = [{ asked: from, end: name.from }, { asked: to, end: name.to }];
    const none = ends.flatMap(({ asked, end }) => (typeof asked === "string" ? [{ why: asked, waits: composed(c, end) }] : []));
    const lost = none.find((x) => !x.waits);
    problems.push({ at, why: (lost ?? none[0])?.why ?? "", ...(lost === undefined ? { later: "arrow" as const } : {}) });
    return [];
  }
  const drawn = allDrawnAs(p.facts.filter((f) => !isMeasured(f)));
  if (typeof drawn === "string") return no(drawn);
  const words = [p.text ?? "", ...p.paras.map((x) => x.text)].filter((t) => t.trim() !== "");
  if (words.length > 1) return no("the words beside an arrow are one line: write them after its line's `: `");
  const [text] = words;
  const connector = {
    from: from.wire,
    to: to.wire,
    heads: headsOf(name.kind),
    ...drawn,
    ...(text === undefined ? {} : { text }),
  };
  const what = `${name.kind === "arrow" ? "an arrow" : `a ${name.kind}`} added from ${from.said} to ${to.said}${text === undefined ? "" : `, with ${q(text)} beside it`}`;
  const add = change(at, what, "deck.shapes", { add: c.slide, connector }, [from.wire.anchor, to.wire.anchor], c.slide, from.key ?? to.key ?? c.after);
  return [{ ...add, makes: pieceKey(c.file, p.line) }];
}
