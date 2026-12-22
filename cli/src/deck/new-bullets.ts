// The lines of a new piece's words typed as the folder shows a list: each line's level, bullet or number set once the
// piece is made, where the look it takes draws it otherwise. A list starts at the left, so a shape whose own words
// stand centred has them there where its line does not say how they are set.
import { unnumbered, type PieceNode } from "@agentic-office/service/ao/deck";
import { change, type At, type Change } from "./change.ts";
import { BULLET, bulletAsked, firstWords, typedBullet } from "./diff-paras.ts";
import { nameToken, paraToken, pieceToken, type NewPieceAt } from "./new-piece.ts";
import { PARA_LOOKS } from "./para-looks.ts";

/** How a line of a list is drawn: its level, and its bullet, the number its list starts with, or "none". */
interface Drawn {
  readonly level: number;
  readonly bullet: string;
}
interface Line extends Drawn {
  readonly text: string;
  /** Its words with the number typed before them, as the receipt says them. */
  readonly said: string;
}

/** A new piece's lines of words, the one on its own line first, each without the bullet or number typed before it. */
export function linesOf(p: PieceNode): Line[] {
  const lead = p.text === null || p.text === "" ? null : typedBullet(p.text);
  return [
    ...(lead === null ? [] : [{ text: lead.words, said: lead.words, level: 1, bullet: lead.bullet ? BULLET : "none" }]),
    ...p.paras.map((x) => ({ text: unnumbered(x), said: x.text, level: x.level, bullet: bulletAsked(x).bullet ?? "none" })),
  ];
}

/** How the piece comes before its lines are set: each line as `drawn` has it in its place, else as its last. */
export interface Comes {
  readonly drawn: readonly Drawn[];
  /** Its words stand elsewhere than at the left. */
  readonly centred: boolean;
}

const isSet = (facts: readonly string[]): boolean => facts.some((f) => PARA_LOOKS.align.is.test(f));

/** How a copy of a standing piece comes: `bullets`, what the deck draws before each line, by its anchor. */
export function asCopied(p: PieceNode, bullets: ReadonlyMap<string, string>): Comes {
  const signOf = (a: string | null): string => bullets.get(a ?? p.anchor ?? "") ?? "none";
  const on = (p.text ?? "") === "" ? [] : [{ level: 1, bullet: signOf(p.anchor) }];
  return { drawn: [...on, ...p.paras.map((x) => ({ level: x.level, bullet: signOf(x.anchor) }))], centred: isSet(p.facts) };
}

/** Whether a line drawn with `had` is drawn as asked already: a list keeps its own sign for the folder's `•`. */
const alike = (had: string, asked: string): boolean =>
  had === asked || (asked === BULLET && had !== "none" && !/\w/u.test(had));

/** What sets the lines of the piece made at `p` as they are typed, `facts` its line's own. */
export function newBullets(p: NewPieceAt, at: At, lines: readonly Line[], comes: Comes, facts: readonly string[]): Change[] {
  const step = (what: string, tool: "deck.style" | "deck.bullets", anchor: string, op: Readonly<Record<string, unknown>>): Change => ({
    ...change(at, what, tool, op, [anchor], p.slide, p.key),
    quiet: true,
  });
  const each = lines.flatMap((x, i) => {
    const had = comes.drawn[i] ?? comes.drawn.at(-1) ?? { level: 1, bullet: "none" };
    const [a, expect] = [paraToken(p.key, i), firstWords(x.text)];
    const drawn = { set: { bullet: x.bullet }, targets: [{ anchor: a, expect }], departure: true };
    return [
      ...(x.level === had.level ? [] : [step(`its line ${i + 1} to level ${x.level}`, "deck.bullets", a, { level: a, to: x.level, expect, alone: true })]),
      // A bullet hangs from where its line's level starts, so it is set once that is.
      ...(alike(had.bullet, x.bullet)
        ? []
        : [{ ...step(`its line ${i + 1} drawn with ${x.bullet === "none" ? "no bullet" : x.bullet}`, "deck.style", a, drawn), ofNewWords: true as const }]),
    ];
  });
  if (!comes.centred || isSet(facts) || lines.every((x) => x.bullet === "none")) return each;
  const left = { set: { align: "left" }, targets: [{ anchor: pieceToken(p.key), expect: nameToken(p.key) }], departure: true };
  return [step("its list starts at the left", "deck.style", pieceToken(p.key), left), ...each];
}
