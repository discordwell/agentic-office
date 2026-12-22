// What a connector's line says of how it is drawn, as facts a save writes: `elbow`, `curved` or `straight`, `dashed` or
// `dotted`, and its `outline 2 pt accent2`, in deck.shapes' own form.
import { isOutline, outlineAsked, type ArrowName } from "@agentic-office/service/ao/deck";
import { q } from "./change.ts";
import { colourOf } from "./diff-colours.ts";

type Said = Readonly<Record<string, unknown>>;

const RUNS = ["straight", "elbow", "curved"] as const;
const DASHES: Readonly<Record<string, string>> = { solid: "solid", dashed: "dash", dotted: "dot" };

/** The arrowheads a line's first word asks. */
export const headsOf = (kind: ArrowName["kind"]): "to" | "both" | "none" =>
  kind === "arrow" ? "to" : kind === "line" ? "none" : "both";

const TAKES = "it takes `elbow`, `curved` or `straight`, `dashed` or `dotted`, and `outline 2 pt accent2`";

/** One fact of a connector's line in deck.shapes' form, or why it is none. */
export function drawnAs(fact: string): Said | string {
  if ((RUNS as readonly string[]).includes(fact)) return { run: fact };
  if (DASHES[fact] !== undefined) return { dash: DASHES[fact] };
  const line = isOutline(fact) ? outlineAsked(fact) : null;
  const color = line === null || line === "none" ? null : colourOf(line.color);
  return line === null || line === "none" || color === null || line.pt <= 0
    ? `${q(fact)} is no fact of a connector's line: ${TAKES}, the colour a theme colour or six hex digits`
    : { width: line.pt, color };
}

/** What a line's facts ask of its connector, or why one of them is not written; those ao works out are left. */
export function allDrawnAs(facts: readonly string[]): Said | string {
  const all = facts.map(drawnAs);
  const why = all.find((x) => typeof x === "string");
  if (typeof why === "string") return why;
  const keys = (all as Said[]).flatMap((x) => Object.keys(x));
  const twice = facts.find((_, i) => keys.indexOf(keys[i] ?? "") !== i);
  return twice === undefined ? Object.assign({}, ...(all as Said[])) as Said : `${q(twice)} is a second of its kind on the line: keep one`;
}
