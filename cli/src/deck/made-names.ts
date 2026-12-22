// What the tokens in a follow-up op stand for once a save's adds have run: each new slide's anchor, each new piece's
// anchor and name, and those of a new slide's placeholder that its line gives a fact of its own.
import type { PieceView } from "@agentic-office/contracts";
import type { DeckTurn } from "./engine.ts";
import { cellToken, nameToken, paraToken, pieceToken } from "./new-piece.ts";
import { newToken } from "./new-slide.ts";
import { reasonOf } from "./reasons.ts";
import type { MadePiece } from "./send.ts";

/** A text with each token put to what it stands for (`names`, token to text); null when one is left. */
export function resolvedText(text: string, names: ReadonlyMap<string, string>): string | null {
  let out = text;
  for (const [token, value] of names) out = out.replaceAll(token, value);
  return /@(?:new|piece|name|cell|para):/u.test(out) ? null : out;
}

/** What a change says, each token put to what it stands for; a piece whose add made none is called what it is. */
export const saidText = (what: string, names: ReadonlyMap<string, string>): string =>
  resolvedText(what, names) ?? what.replace(/\{?@(?:new|piece|name|cell|para):[^\s}]+\}?/gu, "the new piece");

/** Each new slide's token, to the anchor its add gave. */
export const slideNames = (made: ReadonlyMap<string, string>): Map<string, string> =>
  new Map([...made].map(([file, anchor]) => [newToken(file), anchor]));

interface PieceNames {
  /**
   * Each made piece's token to its anchor, and where a read gave them, its name token to its name in the file and its
   * cells' and lines' tokens to their anchors.
   */
  readonly names: ReadonlyMap<string, string>;
  /** Why a made piece's name is not known, by the piece's key. */
  readonly unknown: ReadonlyMap<string, string>;
}

/** A slide's pieces and the members inside them, at any depth. */
const withMembers = (ps: readonly PieceView[]): PieceView[] =>
  ps.flatMap((p) => [p, ...withMembers(p.children)]);

/** A new slide's placeholder its facts name by a key: its name, and its slide as a read names it. */
interface Filled {
  readonly key: string;
  readonly name: string;
  readonly slide: string;
}

/** The made pieces' anchors, and their names as a read of each one's slide gives them; a new slide's placeholders' too. */
export async function pieceNames(
  t: DeckTurn,
  made: ReadonlyMap<string, MadePiece>,
  fills: readonly Filled[],
): Promise<PieceNames> {
  const found = new Map<string, PieceView>();
  const refused = new Map<string, string>();
  const pieces = new Map<string, Pick<MadePiece, "anchor" | "slide">>(made);
  for (const n of new Set([...made.values(), ...fills].map((p) => p.slide))) {
    const out = await t.s.read({ slides: n }, t.call(), t.render);
    if ("outcome" in out)
      refused.set(n, `the read of its slide was refused: ${reasonOf(t, "deck.read", out)}`);
    else if ("projection" in out)
      for (const s of out.projection.slides)
        for (const p of withMembers(s.pieces)) {
          found.set(p.anchor, p);
          const its = fills.find((f) => f.slide === n && f.name === p.placeholder);
          if (its !== undefined) pieces.set(its.key, { anchor: p.anchor, slide: n });
        }
  }
  const names = new Map<string, string>();
  const unknown = new Map<string, string>();
  for (const [key, p] of pieces) {
    names.set(pieceToken(key), p.anchor);
    const view = found.get(p.anchor);
    const name = view?.file.name;
    for (const [r, row] of (view?.table ?? []).entries())
      for (const [c, cell] of row.entries()) names.set(cellToken(key, r, c), cell.anchor);
    // A piece's only line of words is named by the piece's own anchor.
    for (const [i, x] of (view?.units ?? []).flatMap((u) => u.paragraphs.map((q) => q.anchor ?? u.anchor)).entries())
      names.set(paraToken(key, i), x ?? p.anchor);
    // The name goes inside an op's JSON text, so it is put there as a JSON string's characters.
    if (name !== undefined) names.set(nameToken(key), JSON.stringify(name).slice(1, -1));
    else unknown.set(key, refused.get(p.slide) ?? `the read of its slide shows no {${p.anchor}}`);
  }
  return { names, unknown };
}
