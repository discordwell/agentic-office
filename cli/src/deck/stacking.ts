// The drawing order of a slide a save adds pieces to: its lines', back to front, whatever order the adds went in, which
// is by kind (change.ts TOOL_ORDER). Once a slide's new pieces are made and the save's other changes are in, the pieces
// from the first that stands out of its line's order are drawn in front in the order of their lines, in one restack.
// A piece no line shows, as a number the layout gives a new slide, stays behind them.
import type { PieceNode } from "@agentic-office/service/ao/deck";
import { change, sentAs, type Change } from "./change.ts";
import { keptInOrder } from "./diff-paras.ts";
import type { DeckTurn } from "./engine.ts";
import { nameOf } from "./kinds.ts";
import { pieceKey } from "./new-piece.ts";
import { kindNamed } from "./new-shape.ts";
import type { MadePiece } from "./send.ts";

/** A slide's line: the anchor of a piece that stands, or else the key of what its add makes and the placeholder it may fill. */
interface StackLine {
  readonly anchor: string | null;
  readonly key: string;
  readonly place: string | null;
}
/** A slide's top level lines, in order. */
export type Stack = readonly StackLine[];

/** Whether a line of a new slide fills a placeholder: a shape's name reads as one until it is known for a preset's. */
const isFill = (p: PieceNode): boolean => p.kind === "placeholder" && kindNamed(nameOf(p)) !== "shape";

/** The slide's `pieces` with those of its `folder` lines that `copies` make, pieces copied whole, each at its line. */
export function withCopied(file: string, pieces: readonly PieceNode[], folder: readonly PieceNode[], copies: readonly Change[]): PieceNode[] {
  const made = new Set(copies.map((c) => c.makes));
  const copied = folder.filter((p) => made.has(pieceKey(file, p.line))).map((p) => ({ ...p, kind: "shape" as const }));
  return [...pieces, ...copied].sort((a, b) => a.line - b.line);
}

/** What puts a slide's pieces in the order of its lines: nothing where no line asks a new piece, or one alone, last. */
export function inLineOrder(
  c: { readonly file: string; readonly slide: string; readonly after: string | null },
  pieces: readonly PieceNode[],
): Change[] {
  // On a new slide every line is a new piece's, one copied with another slide's anchor too.
  const first = pieces.findIndex((p) => (p.anchor === null || c.after !== null) && !isFill(p));
  if (first < 0 || first === pieces.length - 1) return [];
  const at = { file: c.file, line: pieces[first]?.line ?? null };
  const stack = pieces.map((p) => ({
    anchor: p.anchor,
    key: pieceKey(c.file, p.line),
    place: isFill(p) ? nameOf(p) : null,
  }));
  const what = "the slide's pieces drawn in the order of their lines";
  return [{ ...change(at, what, "deck.place", {}, [], c.slide, c.after), stack, quiet: true }];
}

/** Whether the adds alone left the pieces so: each line from the first new piece's on is one of theirs, made in turn. */
function madeInTurn(stack: Stack, made: ReadonlyMap<string, MadePiece>): boolean {
  const keys = [...made.keys()];
  const turns = stack.slice(stack.findIndex((l) => made.has(l.key))).map((l) => keys.indexOf(l.key));
  return turns.every((n, i) => n >= 0 && (i === 0 || n > (turns[i - 1] ?? 0)));
}

/** The restack `c` asks of its slide as it stands in the turn, whose anchor is `slide`; null where it asks nothing. */
export async function restackOf(
  t: DeckTurn,
  c: Change,
  slide: string,
  made: ReadonlyMap<string, MadePiece>,
): Promise<Change | null> {
  const stack = c.stack ?? [];
  if (!stack.some((l) => made.has(l.key)) || madeInTurn(stack, made)) return null;
  const out = await t.s.read({ slides: `{${slide}}` }, t.call(), t.render);
  const pieces = "projection" in out ? (out.projection.slides.find((s) => s.anchor === slide)?.pieces ?? []) : [];
  const names = new Map(pieces.map((p) => [p.anchor as string, p.file.name] as const));
  const drawn = [...names.keys()];
  const standing = (l: StackLine): string[] =>
    pieces.flatMap((p) => (p.anchor === l.anchor || (l.place !== null && p.placeholder === l.place) ? [p.anchor] : []));
  const asked = [...new Set(stack.flatMap((l) => made.get(l.key)?.pieces ?? standing(l)))].filter((a) => names.has(a));
  const kept = keptInOrder(asked.map((a) => drawn.indexOf(a)));
  if (kept.size === asked.length) return null;
  const front = asked.slice(asked.findIndex((_, i) => !kept.has(i)));
  const op = { targets: front.map((a) => ({ anchor: a, expect: names.get(a) ?? "" })), order: "listed" };
  return sentAs(c, { op, anchors: front, slide });
}
