// A connector's words on its line: `arrow from {a} right to {b} left`, the pieces it joins in the way its arrowhead
// points, each by its anchor, or a new piece of the same save by its words in quotes, and the side of each it leaves
// or meets; `line` with no head, `double arrow` with two. An end glued to nothing is left out, and one that joins
// nothing at all is its kind alone, `arrow`, in the box after it.
export type ArrowSide =
  | "top"
  | "right"
  | "bottom"
  | "left"
  | "top left"
  | "top right"
  | "bottom left"
  | "bottom right";

/** An end as a line writes it: the piece's anchor, or its words where it has none yet, and the side where one is given. */
export interface ArrowEnd {
  readonly anchor: string | null;
  readonly words: string | null;
  readonly side: ArrowSide | null;
}

export interface ArrowName {
  readonly kind: "arrow" | "double arrow" | "line";
  readonly from: ArrowEnd | null;
  readonly to: ArrowEnd | null;
}

const SIDE = "(?:top|bottom)(?: (?:left|right))?|left|right";
const END = `(?:\\{([a-z0-9]+)\\}|"([^"]*)")(?: (${SIDE}))?`;
const NAMED = new RegExp(
  `^(arrow|double arrow|line)(?= (?:from|to) )(?: from ${END})?(?: to ${END})?(?=$| ·|:)`,
  "u",
);

const endOf = (anchor?: string, words?: string, side?: string): ArrowEnd | null =>
  anchor === undefined && words === undefined
    ? null
    : { anchor: anchor ?? null, words: words ?? null, side: (side ?? null) as ArrowSide | null };

/** A connector that joins nothing by its name alone; an older folder's `connector` says no more than a line. */
const BARE: Readonly<Record<string, ArrowName["kind"]>> = {
  arrow: "arrow",
  "double arrow": "double arrow",
  line: "line",
  connector: "line",
};

/** What the words that name a connector say, by its ends or alone; null for any others. */
export function arrowOf(label: string): ArrowName | null {
  const bare = Object.hasOwn(BARE, label) ? BARE[label] : undefined;
  if (bare !== undefined) return { kind: bare, from: null, to: null };
  const m = NAMED.exec(label);
  if (m === null || m[0] !== label) return null;
  return { kind: m[1] as ArrowName["kind"], from: endOf(m[2], m[3], m[4]), to: endOf(m[5], m[6], m[7]) };
}

/** How much of a piece's line, its anchor off, names a connector by its ends; 0 for any other. */
export const arrowLead = (line: string): number => NAMED.exec(line)?.[0].length ?? 0;

/** Whether a line is a connector's by its name alone, or starts as one that names its ends, well or not. */
export const isArrowLine = (label: string): boolean =>
  /^(?:arrow|double arrow|line) (?:from|to)\b/u.test(label) || Object.hasOwn(BARE, label);
