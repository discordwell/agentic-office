// The faults of a slide's connectors, read off its file's lines: one that runs through a piece or another's words, that
// slants by a hair because one of its two pieces stands a hair out of line, or that slants where the slide's others go
// across, down or turn; and, against what ao open showed, one that ends in nothing since a piece it joined is gone and
// words that no longer stand beside theirs. Each names the line that puts it right.
import { arrowOf, type ArrowName } from "@agentic-office/service/ao/deck";
import type { Overlap } from "@agentic-office/deck/overlaps";

interface Found extends Overlap {
  readonly size: number | null;
}

interface Line {
  readonly anchor: string;
  readonly head: string;
  readonly arrow: ArrowName | null;
  readonly facts: readonly string[];
  readonly x: number;
  readonly y: number;
  readonly w: number;
  readonly h: number;
  readonly line: number;
}

const PIECE = /^ *(\{([a-z0-9]+)\} (.*?)) · x ([\d.-]+) y ([\d.-]+) w ([\d.-]+) h ([\d.-]+)(.*)$/u;

function linesOf(text: string): Line[] {
  return text.split("\n").flatMap((l, i) => {
    const m = PIECE.exec(l);
    if (m === null) return [];
    const [x, y, w, h] = [m[4], m[5], m[6], m[7]].map(Number) as [number, number, number, number];
    const facts = (m[8]?.split(": ")[0] ?? "").split(" · ").filter((f) => f !== "");
    return [{ anchor: m[2] ?? "", head: m[1] ?? "", arrow: arrowOf(m[3] ?? ""), facts, x, y, w, h, line: i + 1 }];
  });
}

/** A connector joined at both ends, with the lines of the two pieces. */
interface Both {
  readonly l: Line;
  readonly arrow: ArrowName;
  readonly from: Line;
  readonly to: Line;
}

function joinedIn(lines: readonly Line[]): Both[] {
  const by = new Map(lines.map((l) => [l.anchor, l] as const));
  return lines.flatMap((l) => {
    const [from, to] = [by.get(l.arrow?.from?.anchor ?? ""), by.get(l.arrow?.to?.anchor ?? "")];
    return l.arrow === null || from === undefined || to === undefined ? [] : [{ l, arrow: l.arrow, from, to }];
  });
}

const list = (xs: readonly string[]): string =>
  xs.length < 2 ? (xs[0] ?? "") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1)}`;

const found = (l: Line, kind: string, text: string, size: number | null = null): Found => ({
  piece: l.head,
  key: `${l.anchor}>${kind}`,
  text,
  line: l.line,
  size,
});

const THROUGH = /^runs through \{([a-z0-9]+)\}(?:, which (a straight line|an elbow|a curve) (from .+) goes round)?$/u;
const RUN: Readonly<Record<string, string>> = { "an elbow": " · elbow", "a curve": " · curved" };

/**
 * For a piece no arrow joins yet, of the size of both ends, whose line stands between theirs, a step put in: the two
 * arrows by way of it.
 */
function byWayOf({ arrow, from, to }: Both, x: Line | undefined, joined: ReadonlySet<string>): string {
  if (x === undefined || joined.has(x.anchor)) return "";
  const [first, last] = [from, to].map((p) => p.line).sort((p, q) => p - q) as [number, number];
  const alike = [from, to].every((p) => Math.abs(p.w - x.w) <= HAIR && Math.abs(p.h - x.h) <= HAIR);
  if (!alike || x.line <= first || x.line >= last) return "";
  const name = (a: Line, b: Line): string => `\`${arrow.kind} from {${a.anchor}} to {${b.anchor}}\``;
  return `; or, where {${x.anchor}} is a step between the two, delete it and write ${name(from, x)} and ${name(x, to)}`;
}

/** The pieces a connector runs through, a line each, with the way round as its line writes it. */
const through = (b: Both, lines: readonly Line[], all: readonly Both[]): Found[] => {
  const { l, arrow } = b;
  const joined = new Set(all.flatMap((x) => [x.from.anchor, x.to.anchor]));
  return l.facts.flatMap((f) => {
    const m = THROUGH.exec(f);
    if (m === null) return [];
    const way =
      m[3] === undefined
        ? `move {${m[1]}} clear of it, or one of the two it joins`
        : `write its line as \`{${l.anchor}} ${arrow.kind} ${m[3]}${RUN[m[2] ?? ""] ?? ""}\`, which goes round`;
    const step = byWayOf(b, lines.find((x) => x.anchor === m[1]), joined);
    return [found(l, `through ${m[1]}`, `it runs through {${m[1]}}: ${way}${step}`)];
  });
};

const RUNS = /^it runs through (\{[a-z0-9]+\}): /u;

/** Faults with those of one connector that runs through several pieces as one, its first, which names them all. */
export function throughOnce<T extends Found>(faults: readonly T[]): T[] {
  const over = Map.groupBy(faults, (f) => (RUNS.test(f.text) ? (f.key.split(">")[0] ?? "") : ""));
  return faults.flatMap((f) => {
    const all = RUNS.test(f.text) ? (over.get(f.key.split(">")[0] ?? "") ?? [f]) : [f];
    if (all[0] !== f) return [];
    const pieces = all.map((x) => RUNS.exec(x.text)?.[1] ?? "");
    return [all.length === 1 ? f : { ...f, text: f.text.replace(RUNS, () => `it runs through ${list(pieces)}: `) }];
  });
}

/** The least and the most that two pieces meant to stand in line are out of it by, in inches. */
const [HAIR, OUT] = [0.02, 0.12];
const ACROSS = new Set(["left", "right"]);
const UPRIGHT = new Set(["top", "bottom"]);
const NEAR = 0.006;
/** How far words stand right of a connector that runs down, and the most that words beside one stand off it, in inches. */
const [SIDE, BESIDE] = [0.05, 0.15];

type Axis = { readonly at: "x" | "y"; readonly size: "w" | "h"; readonly less: string; readonly more: string };
const ROW: Axis = { at: "y", size: "h", less: "higher", more: "lower" };
const COLUMN: Axis = { at: "x", size: "w", less: "further left", more: "further right" };

const middle = (l: Line, a: Axis): number => l[a.at] + l[a.size] / 2;

/** A connector that slants, or turns, by a hair: the one of its two pieces fewer others stand in line with is out. */
function hair({ l, arrow, from, to }: Both, lines: readonly Line[]): Found[] {
  const sides = [arrow.from?.side ?? "", arrow.to?.side ?? ""];
  const axis = sides.every((s) => ACROSS.has(s)) ? ROW : sides.every((s) => UPRIGHT.has(s)) ? COLUMN : null;
  if (axis === null || sides[0] === sides[1]) return [];
  const by = Math.abs(middle(from, axis) - middle(to, axis));
  if (by <= HAIR || by > OUT || Math.abs(l[axis.size] - by) > NEAR * 2) return [];
  const mates = (x: Line): number =>
    lines.filter((o) => o !== x && o.arrow === null && Math.abs(middle(o, axis) - middle(x, axis)) < NEAR).length;
  const [out, other] = mates(from) < mates(to) ? [from, to] : [to, from];
  const now = middle(other, axis) - out[axis.size] / 2;
  const turns = l.facts.some((f) => f === "elbow" || f === "curved");
  const where = middle(out, axis) > middle(other, axis) ? axis.more : axis.less;
  const text = `it ${turns ? "turns" : "slants"} by ${by.toFixed(2)} in, as {${out.anchor}} stands that much ${where} than {${other.anchor}}: write \`${axis.at} ${now.toFixed(2)}\` for \`${axis.at} ${out[axis.at].toFixed(2)}\` on {${out.anchor}}'s line`;
  return [found(l, "out of line by a hair", text, by)];
}

const slants = ({ l }: Both): boolean =>
  l.w > OUT && l.h > OUT && !l.facts.some((f) => f === "elbow" || f === "curved");
/** So many other connectors that all go across, down or turn are a slide's way of drawing them. */
const MANY = 3;

function aslant(b: Both, all: readonly Both[]): Found[] {
  const others = all.filter((o) => o !== b);
  if (!slants(b) || others.length < MANY || others.some(slants) || b.l.facts.some((f) => THROUGH.test(f))) return [];
  return [found(b.l, "aslant", "it slants, where the slide's others go across, down or turn: add ` · elbow` to its line")];
}

/** The faults of a slide's connectors that its lines alone show. */
export function arrowFaults(text: string): Found[] {
  if (!/^ *\{[a-z0-9]+\} (?:arrow|double arrow|line) from /mu.test(text)) return [];
  const lines = linesOf(text);
  const all = joinedIn(lines);
  // One piece a hair out of line is one fault, though several connectors slant for it.
  const out = new Set<string>();
  const once = all.flatMap((b) => hair(b, lines)).filter(({ text: t }) => {
    const write = t.slice(t.indexOf(": write "));
    return !out.has(write) && out.add(write);
  });
  return [...all.flatMap((b) => through(b, lines, all)), ...once, ...all.flatMap((b) => aslant(b, all))];
}

/** What a deck's connectors joined and which words stood beside one, as its files first showed them, by their anchors. */
export interface Joins {
  readonly joins: readonly (readonly [string, string])[];
  readonly beside: readonly (readonly [string, string])[];
}

/** What ao open's record may hold of them. */
type Kept = { readonly [K in keyof Joins]?: Joins[K] | undefined } | null;

const besideOf = (l: Line): string | undefined =>
  l.facts.map((f) => /^beside \{([a-z0-9]+)\}$/u.exec(f)?.[1]).find((a) => a !== undefined);

function joinsOf(text: string): Joins {
  const lines = linesOf(text);
  return {
    joins: lines.flatMap((l) =>
      l.arrow === null || l.arrow.from === null || l.arrow.to === null
        ? []
        : [[l.anchor, l.head.slice(l.anchor.length + 3)] as const],
    ),
    beside: lines.flatMap((l) => {
      const at = besideOf(l);
      return at === undefined ? [] : [[l.anchor, at] as const];
    }),
  };
}

/** What was kept of a deck's connectors with what `texts` show of them now over it; null where that changes nothing. */
export function withJoins(had: Kept, texts: readonly string[]): Joins | null {
  const now = texts.map(joinsOf);
  const both = (k: keyof Joins) => [new Map(had?.[k] ?? []), now.flatMap((x) => x[k])] as const;
  const news = (k: keyof Joins): boolean => {
    const [was, is] = both(k);
    return is.some(([a, b]) => was.get(a) !== b);
  };
  if (!news("joins") && !news("beside")) return null;
  const over = (k: keyof Joins): Joins["joins"] => {
    const [was, is] = both(k);
    return [...new Map([...was, ...is])];
  };
  return { joins: over("joins"), beside: over("beside") };
}

/** A connector that joined two pieces and now ends in nothing: what it joined, and the end of it that is loose. */
interface Loose {
  readonly l: Line;
  readonly kind: ArrowName["kind"];
  readonly from: string;
  readonly to: string;
  readonly lost: "from" | "to";
}

function looseIn(lines: readonly Line[], had: ReadonlyMap<string, string>): Loose[] {
  return lines.flatMap((l): Loose[] => {
    const was = arrowOf(had.get(l.anchor) ?? "");
    const [from, to] = [was?.from?.anchor ?? null, was?.to?.anchor ?? null];
    if (was === null || from === null || to === null) return [];
    const both = { l, kind: was.kind, from, to };
    return [
      ...(l.arrow?.from == null ? [{ ...both, lost: "from" as const }] : []),
      ...(l.arrow?.to == null ? [{ ...both, lost: "to" as const }] : []),
    ];
  });
}

/** What puts the connectors right that joined one piece that is gone: its two neighbours joined, and the others gone. */
function mended(at: readonly Loose[], lines: readonly Line[]): string {
  const there = new Set(lines.map((l) => l.anchor));
  const [into, out] = [
    at.filter((x) => x.lost === "to" && there.has(x.from)),
    at.filter((x) => x.lost === "from" && there.has(x.to)),
  ];
  const [one] = out.length === 1 ? out : into;
  const led =
    one === undefined || (out.length !== 1 && into.length !== 1)
      ? []
      : (out.length === 1 ? into : out)
          .map((x) => ({ x, from: out.length === 1 ? x.from : one.from, to: out.length === 1 ? one.to : x.to }))
          .filter((x) => x.from !== x.to);
  const gone = at.filter((x) => !led.some((k) => k.x.l === x.l)).map((x) => x.l.anchor);
  const words = lines.filter((l) => gone.includes(besideOf(l) ?? "")).map((l) => l.anchor);
  const off = [...new Set([...gone, ...words])].map((a) => `{${a}}`);
  const away = off.length === 0 ? "" : `delete the line${off.length === 1 ? "" : "s"} of ${list(off)}`;
  if (led.length === 0) return `${away}, or lead ${gone.length === 1 ? "it" : "them"} to another piece`;
  const write = `write ${list(led.map(({ x, from, to }) => `\`{${x.l.anchor}} ${x.kind} from {${from}} to {${to}}\``))}`;
  return `${write}${away === "" ? "" : `, and ${away}`}`;
}

/** Whether a piece stands at a connector's loose end: against its box, and no lane that holds it. */
function meets(p: Line, x: Loose): boolean {
  const by = 0.06;
  const { l } = x;
  if (p.arrow !== null || besideOf(p) !== undefined || p.anchor === x.from || p.anchor === x.to) return false;
  if (p.x <= l.x && p.y <= l.y && p.x + p.w >= l.x + l.w && p.y + p.h >= l.y + l.h) return false;
  return p.x <= l.x + l.w + by && p.x + p.w >= l.x - by && p.y <= l.y + l.h + by && p.y + p.h >= l.y - by;
}

/** The connectors that joined a piece that is gone: one fault for all of a piece, led to the one that stands there now. */
function loosened(lines: readonly Line[], had: ReadonlyMap<string, string>): Found[] {
  const all = looseIn(lines, had);
  const pieces = new Set(all.map((x) => x[x.lost]));
  return [...pieces].flatMap((gone) => {
    const at = all.filter((x) => x[x.lost] === gone);
    const [first] = at;
    if (first === undefined) return [];
    const new_ = lines.find((p) => at.every((x) => meets(p, x)));
    const fix =
      new_ === undefined
        ? mended(at, lines)
        : `write ${list(at.map((x) => `\`{${x.l.anchor}} ${x.kind} from {${x.lost === "from" ? new_.anchor : x.from}} to {${x.lost === "to" ? new_.anchor : x.to}}\``))}`;
    const who = at.length === 1 ? "it ends" : `${list([...new Set(at.map((x) => `{${x.l.anchor}}`))])} end`;
    return [found(first.l, "ends in nothing", `${who} in nothing, as the piece joined there is gone: ${fix}`)];
  });
}

type Spot = Pick<Line, "x" | "y" | "w" | "h">;
const onOne = (a: Spot, b: Spot): boolean =>
  a.x < b.x + b.w - NEAR && b.x < a.x + a.w - NEAR && a.y < b.y + b.h - NEAR && b.y < a.y + a.h - NEAR;
const gapOf = (a: Spot, b: Spot): number =>
  Math.hypot(Math.max(b.x - a.x - a.w, a.x - b.x - b.w, 0), Math.max(b.y - a.y - a.h, a.y - b.y - b.h, 0));

/** `at` moved by its own least steps one way along an axis until it lies on none of `others`. */
function clearOf(at: Spot, others: readonly Spot[], axis: Axis, way: 1 | -1): Spot {
  const by = others.find((o) => onOne(at, o));
  if (by === undefined) return at;
  const to = way === 1 ? by[axis.at] + by[axis.size] : by[axis.at] - at[axis.size];
  return clearOf({ ...at, [axis.at]: to }, others, axis, way);
}

/**
 * The room words `l` have beside a connector that runs across or down: above its middle or right of it, on no other
 * piece, and past the pieces it joins where they leave no room between them; null for one that slants or turns.
 */
function roomBeside(l: Line, at: Line, lines: readonly Line[]): Spot | null {
  const axis = at.h <= HAIR ? ROW : at.w <= HAIR ? COLUMN : null;
  if (axis === null) return null;
  const holds = (p: Line): boolean => p.x <= at.x && p.y <= at.y && p.x + p.w >= at.x + at.w && p.y + p.h >= at.y + at.h;
  const others = lines.filter((p) => p !== l && p.arrow === null && !holds(p));
  const mid = { x: at.x + at.w / 2 - l.w / 2, y: at.y + at.h / 2 - l.h / 2, w: l.w, h: l.h };
  const [first, second] =
    axis === ROW ? [{ ...mid, y: at.y - l.h }, { ...mid, y: at.y }] : [{ ...mid, x: at.x + SIDE }, { ...mid, x: at.x - SIDE - l.w }];
  const [a, b] = [clearOf(first, others, axis, axis === ROW ? -1 : 1), clearOf(second, others, axis, axis === ROW ? 1 : -1)];
  return a[axis.at] >= 0 && gapOf(a, at) <= gapOf(b, at) + NEAR ? a : b;
}

function strayed(lines: readonly Line[], had: ReadonlyMap<string, string>): Found[] {
  return lines.flatMap((l) => {
    const arrow = had.get(l.anchor);
    if (arrow === undefined || l.arrow !== null || besideOf(l) !== undefined) return [];
    const at = lines.find((x) => x.anchor === arrow);
    if (at === undefined)
      return [found(l, "off its arrow", `it stood beside {${arrow}}, which is gone: delete its line, or put it beside another arrow`)];
    const room = roomBeside(l, at, lines);
    // Words as near as the pieces around leave room for stand where a person puts them.
    if (room !== null && gapOf(l, at) <= gapOf(room, at) + BESIDE) return [];
    const write =
      room === null
        ? "write the `x` and `y` that put it against that arrow"
        : `write \`x ${room.x.toFixed(2)} y ${room.y.toFixed(2)}\` on its line`;
    return [found(l, "off its arrow", `it stood beside {${arrow}} and stands off it: ${write}`)];
  });
}

/** The faults of a slide's connectors and their words against what the deck's files first showed of them. */
export function leftLoose(text: string, was: Kept): Found[] {
  if ((was?.joins ?? []).length === 0) return [];
  const lines = linesOf(text);
  return [...loosened(lines, new Map(was?.joins)), ...strayed(lines, new Map(was?.beside))];
}
