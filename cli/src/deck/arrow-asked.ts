// The line of a connector that stands, written otherwise: led to other pieces or other sides of them, given an arrowhead
// or none, or drawn as an elbow or dashed. One op of deck.shapes (`connector` with `of`) asks it all; its outline's width
// and colour go with any shape's (diff-outline.ts). An end whose piece changes takes the side its line newly writes, else
// the one a person would choose.
import { arrowOf, type ArrowEnd, type PieceNode } from "@agentic-office/service/ao/deck";
import { IS_WAY, pointsIn, wayAsked } from "./arrow-points.ts";
import { allDrawnAs, headsOf } from "./arrow-words.ts";
import { change, q, type At, type Change, type Problem } from "./change.ts";
import { sameKind } from "./facts.ts";
import { endAsked, type EndAsked } from "./new-arrow.ts";

export interface AskedCtx {
  readonly file: string;
  readonly slide: string;
  readonly names: ReadonlyMap<string, string>;
  readonly pieces: readonly PieceNode[];
}

/** What a line with an end or a fact taken off falls back to. */
const LEFT_OFF: readonly (readonly [RegExp, string])[] = [
  [/^(?:elbow|curved)$/u, "straight"],
  [/^(?:dashed|dotted)$/u, "solid"],
];

/** The line's facts that ask another look, and the plain form of each the line leaves out. */
function looksAsked(base: PieceNode, now: PieceNode): string[] {
  const typed = now.facts.filter((f) => !base.facts.includes(f) && LOOKS.some((l) => sameKind(l, f)));
  const off = LEFT_OFF.flatMap(([is, plain]) =>
    base.facts.some((f) => is.test(f)) && !now.facts.some((f) => sameKind(f, plain)) ? [plain] : [],
  );
  return [...typed, ...off];
}
const LOOKS = ["elbow", "dashed"];

/** An end the line writes otherwise than the folder showed it; null for one as it was. */
function endNow(c: AskedCtx, was: ArrowEnd | null, is: ArrowEnd | null): EndAsked | string | null {
  if (is === null) return was === null ? null : "an arrow joins two pieces: write both, or delete the arrow's line";
  if (was !== null && was.anchor === is.anchor && was.side === is.side) return null;
  const moved = was === null || was.anchor !== is.anchor;
  return endAsked(c, moved && was?.side === is.side ? { ...is, side: null } : is);
}

/** The op a connector's line asks past its box, or none; a line it cannot read is named. */
export function arrowAsked(c: AskedCtx, base: PieceNode, now: PieceNode, problems: Problem[]): Change[] {
  const a = base.anchor ?? "";
  const at: At = { file: c.file, line: now.line };
  const no = (why: string): Change[] => {
    problems.push({ at, why });
    return [];
  };
  const [was, is] = [arrowOf(base.label), arrowOf(now.label)];
  if (is === null)
    return now.label === base.label
      ? []
      : no(`${q(now.label)} names no two pieces: write \`{${a}} arrow from {a1b2c3} to {d4e5f6}\``);
  const [from, to] = [endNow(c, was?.from ?? null, is.from), endNow(c, was?.to ?? null, is.to)];
  if (typeof from === "string") return no(from);
  if (typeof to === "string") return no(to);
  const looks = looksAsked(base, now);
  const drawn = allDrawnAs(looks);
  if (typeof drawn === "string") return no(drawn);
  const words = now.text?.trim() ?? "";
  const loose = is.from === null && is.to === null && was?.from === null && was.to === null;
  const [had, way] = [wayAsked(base.facts), wayAsked(now.facts)];
  const turns = loose && (had.left !== way.left || had.up !== way.up) ? (now.box ?? base.box) : null;
  if (loose && words !== "") return no(`a ${is.kind} that joins nothing holds no words: write ${q(words)} as a \`text box\` of its own beside it`);
  const connector = {
    ...(turns === null ? {} : { points: pointsIn(turns, way) }),
    ...(from === null ? {} : { from: from.wire }),
    ...(to === null ? {} : { to: to.wire }),
    ...(was?.kind === is.kind ? {} : { heads: headsOf(is.kind) }),
    ...drawn,
    ...(words === "" ? {} : { text: words }),
  };
  if (Object.keys(connector).length === 0) return [];
  const end = (word: string, e: EndAsked | null, stays: ArrowEnd | null): string =>
    `${word} ${e === null ? `{${stays?.anchor ?? ""}}` : e.said}`;
  const led = from === null && to === null && was?.kind === is.kind
    ? []
    : [loose ? (is.kind === "arrow" ? "an arrow" : `a ${is.kind}`) : `${is.kind} ${end("from", from, is.from)} ${end("to", to, is.to)}`];
  const turned = turns === null ? [] : [now.facts.find((f) => IS_WAY.test(f)) ?? "drawn to the right and down"];
  const said = [...led, ...turned, ...looks, ...(words === "" ? [] : [`${q(words)} beside it`])].join(", ");
  const op = { add: c.slide, connector: { of: { anchor: a, expect: c.names.get(a) ?? "" }, ...connector } };
  const anchors = [a, ...[from, to].flatMap((e) => (e === null ? [] : [e.wire.anchor]))];
  return [change(at, `{${a}} is now ${said}`, "deck.shapes", op, anchors, c.slide, from?.key ?? to?.key ?? null)];
}
