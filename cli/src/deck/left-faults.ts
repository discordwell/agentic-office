// A deck's faults a person would send it back for, of those still in the file after a save (faults.ts), in the words
// that hand them over (still-faults.ts): where, what a viewer sees, what to write. Left to the receipts: what a face
// that is not here leaves unsure (an overflow that may be, a line more), a picture or shape past an edge, which may be
// meant, and text under its body's size. A piece whose words overflow is named for that alone, as its words over
// another piece or past an edge come of it.
import type { StillFault } from "@agentic-office/service/ao/found";
import type { Standing } from "./faults.ts";
import { brokenIn } from "@agentic-office/deck/broken-words";
import { slideSizeIn, type DeckBase } from "@agentic-office/deck/folder";
import type { FaultLine } from "./last-lines.ts";
import { plainLine } from "./plain-line.ts";

/** An overflow this small shows in no slide. */
const SEEN = 0.1;
/** Words past an edge or over a drawing by less than this are not seen to be. */
const HAIR = 0.02;
/** A piece keeps its foot when it moves down only while this much of its height is left. */
const LEAST_H = 0.4;
const QUOTED = 40;

const cut = (t: string): string => (t.length <= QUOTED ? t : `${t.slice(0, QUOTED - 1).trimEnd()}…`);

/** The index of a piece's own line in a slide's file; -1 for none. */
const lineOfPiece = (lines: readonly string[], anchor: string): number =>
  lines.findIndex((l) => l.trimStart().startsWith(`{${anchor}} `));

/** Lines under a piece's own that are none of its words: a ⚑, a picture's description. */
const NO_WORDS = /^\s*(?:⚑|alt: )/u;

const indentOf = (line: string): number => line.length - line.trimStart().length;

/** The first words of a piece: its line's own, else its first paragraph's or cell's, further in under it; the line of the next piece of its group is not. */
function wordsOf(lines: readonly string[], anchor: string): string {
  const at = lineOfPiece(lines, anchor);
  if (at < 0) return "";
  const own = /: (.*)$/u.exec(lines[at] ?? "")?.[1] ?? "";
  const under = lines.slice(at + 1).find((l) => !NO_WORDS.test(l)) ?? "";
  const words = own !== "" ? own : indentOf(under) > indentOf(lines[at] ?? "") ? under : "";
  return plainLine(words);
}

const BOX = / · x (-?[\d.]+) y (-?[\d.]+) w ([\d.]+) h ([\d.]+)/u;

/** The line a size goes on, which the fix names by its number. */
const LINE_END = / to the end of the `\{[^`]+` line/u;
/** A fix that says itself on which lines. */
const LINES_NAMED = / on lines? \d/u;

/** What to write to move the piece whose line this is `by` inches to `side`: its place, and less height where it would leave the slide. */
function moveText(line: string, side: string, by: number, foot: number | null): string | null {
  const [, x = "", y = "", , h = ""] = BOX.exec(line) ?? [];
  if (x === "") return null;
  const across = side === "left" || side === "right";
  const was = across ? x : y;
  const now = (Number(was) + (side === "up" || side === "left" ? -by : by)).toFixed(2);
  if (Number(now) < 0) return null;
  const write = `write \`${across ? "x" : "y"} ${now}\` for \`${across ? "x" : "y"} ${was}\``;
  if (side !== "down" || foot === null || Number(now) + Number(h) <= foot) return write;
  const left = Number(h) - by;
  return left < LEAST_H ? null : `${write} and \`h ${left.toFixed(2)}\` for \`h ${h}\``;
}

/** The most a table or a chart made smaller is kept in from the edge it ran past. */
const MARGIN = 0.5;

/**
 * What to write to keep a table or a chart that runs past the slide's `side` on it: as far from its right edge as it
 * starts from the left, or half an inch, where it stands; one that would lose half its size that way is moved.
 */
function ontoSlide(line: string, side: string, size: { readonly w: number; readonly h: number } | null): string {
  const [x = 0, y = 0, w = 0, h = 0] = (BOX.exec(line) ?? []).slice(1).map(Number);
  const [key, from, was, whole] = side === "right" ? (["w", x, w, size?.w ?? 0] as const) : (["h", y, h, size?.h ?? 0] as const);
  const to = whole - from - Math.max(0, Math.min(from, MARGIN));
  if ((side !== "right" && side !== "bottom") || to < was / 2) return "move it onto the slide, or make it smaller";
  const written = `write \`${key} ${to.toFixed(2)}\` for \`${key} ${was.toFixed(2)}\``;
  return `${written}, which ${key === "w" && /^\s*\{\w+\} table\b/u.test(line) ? "narrows its columns alike" : "keeps it on the slide"}`;
}

/** A fault's own words, after the ⚑ its line starts with. */
const plain = (f: Standing): string => f.text.replace(/^⚑ /u, "");
/** What a ⚑ line says to write, after what it found. */
const afterColon = (text: string): string => text.slice(text.indexOf(": ") + 2);
const kindOf = (f: Standing): string => f.key.slice(f.key.indexOf(">") + 1);
const pieceOf = (f: Standing): string => f.key.slice(0, f.key.indexOf(">"));
/** A piece as its line names it, "picture \"Picture 3\"", its anchor left out. */
const nameOf = (f: Standing): string => f.piece.replace(/^\{[a-z0-9]+\} /u, "").split(" · ")[0] ?? "";

/** What a viewer sees of a fault, what to write, and how bad it is; null for one that stays with the receipts. */
interface Told {
  readonly seen: string;
  readonly fix: string;
  readonly rank: number;
}

const FRONT =
  /^in front of (.+?) ?\{([a-z0-9]+)\}(.*?), overlapping it by ([\d.]+ × [\d.]+) in(, covering its text)?(?:; moving (it|\{[a-z0-9]+\}) (\w+) ([\d.]+) in (clears it|sets it whole on \{[a-z0-9]+\}))?((?:;|, or) its line moved above)?/u;
const PICTURED = /^(?:picture|chart)\b/u;

/** Whether the piece whose line is `own` has the other's whole box inside its own. */
function holdsAll(own: string, other: string): boolean {
  const [a, b] = [own, other].map((l) => (BOX.exec(l) ?? []).slice(1).map(Number));
  const [x = 0, y = 0, w = 0, h = 0] = a ?? [];
  const [ox = 0, oy = 0, ow = 0, oh = 0] = b ?? [];
  return ox >= x && oy >= y && ox + ow <= x + w && oy + oh <= y + h;
}

/** Words with nothing behind them on a picture or a chart are a caption or a label more often than a fault: null. */
function frontTold(f: Standing, lines: readonly string[], foot: number | null): Told | null {
  const m = FRONT.exec(f.text);
  if (m === null) return null;
  const [, kind = "", other = "", , size = "", covers = "", mover = "", side = "", by = "", does = "", behind = ""] = m;
  if (covers === "" && PICTURED.test(kind) && !PICTURED.test(nameOf(f))) return null;
  const words = wordsOf(lines, other);
  const what = `${kind}${words === "" ? "" : ` "${cut(words)}"`}`;
  const own = lines[lineOfPiece(lines, pieceOf(f))] ?? "";
  // A footer or a title stays where every slide has it: the other piece is the one to move.
  const move = side === "" ? null : mover === "it" ? moveText(own, side, Number(by), foot) : `move ${mover} ${side} ${by} in`;
  if (does.startsWith("sets ")) return { seen: `it runs ${by} in past the edge of the ${what} behind it`, fix: move ?? `move it ${side} ${by} in`, rank: 1 };
  // A picture that meets the edge of some words is moved clear of them; a panel, or a photo with its caption on it, goes behind.
  const under = behind !== "" && (move === null || !PICTURED.test(nameOf(f)) || holdsAll(own, lines[lineOfPiece(lines, other)] ?? ""));
  return {
    seen: covers === "" ? `it runs over the ${what}, ${size} in of it` : `it hides words of the ${what}, ${size} in of it`,
    fix: under ? `move its line above {${other}}'s, which draws it behind` : move ?? "move one of the two clear of the other, or make it smaller",
    rank: 1,
  };
}

/** Words over what the layout or master draws (over.ts): the drawing, where, and the move that clears it. */
const OVER =
  /^words over (.+?)(?:, where the inks meet)? at x ([\d.-]+) y ([\d.-]+) .*?, (up|down|left|right) ([\d.]+) in clears it(?:, but .*, so (.+?) clears? it)?/u;

function overTold(f: Standing, lines: readonly string[], foot: number | null): Told | null {
  const m = OVER.exec(plain(f));
  if (m === null) return null;
  const [, what = "", x = "", y = "", side = "", by = "", less = ""] = m;
  const own = lines[lineOfPiece(lines, pieceOf(f))] ?? "";
  const up = /^(\w+ [\d.]+ in) and /u.exec(less)?.[1];
  const room = `${up === undefined ? "" : `move it ${up} and `}give it fewer words, or set its text smaller`;
  const fix = less !== "" ? room : (moveText(own, side, Number(by), foot) ?? `move it ${side} ${by} in`);
  return { seen: `its words run over ${what}, at x ${x} y ${y}`, fix, rank: 1 };
}

/** Words under a piece drawn in front of them (under.ts): "…; <how to clear it>". */
const UNDER = /^words under (.+?), drawn in front of them at .*? w ([\d.]+) h ([\d.]+); (.*)$/u;

/** Words with each anchor in them written as the words of its piece, which a person sees. */
const named = (text: string, lines: readonly string[]): string =>
  text.replace(/\{([a-z0-9]+)\}/gu, (all, a: string) => {
    const words = wordsOf(lines, a);
    return words === "" ? all : `"${cut(words)}"`;
  });

/** A connector's fault, or that of the words beside one (arrow-faults.ts), and how bad it is. */
const ARROWS: readonly (readonly [RegExp, number])[] = [
  [/^ends in nothing$/u, 1],
  [/^(?:through |off its arrow$)/u, 2],
  [/^(?:aslant|out of line by a hair)$/u, 3],
];

function arrowTold(f: Standing, lines: readonly string[]): Told | null {
  const rank = ARROWS.find(([is]) => is.test(kindOf(f)))?.[1];
  if (rank === undefined) return null;
  const seen = rank === 1 ? "it ends in nothing, as the piece it joined is gone" : named(f.text.slice(0, f.text.indexOf(": ")), lines);
  return { seen, fix: afterColon(f.text), rank };
}

/** A word drawn broken: which, and what keeps it whole. */
function brokenTold(f: Standing, lines: readonly string[]): Told | null {
  const word = brokenIn(f.text);
  if (word === null) return null;
  const box = BOX.exec(lines[lineOfPiece(lines, pieceOf(f))] ?? "");
  const [, side = "w", now] = /; `([wh]) ([\d.]+)` keeps it whole$/u.exec(f.text) ?? [];
  const was = box?.[side === "w" ? 3 : 4];
  const fix =
    now === undefined || was === undefined
      ? f.text.replace(/^.*? inside the word, which (?:is wider than its box|needs a column [^:]*|is longer than its upright \w+): /u, "")
      : `write \`${side} ${now}\` for \`${side} ${was}\`, which keeps it whole; else a smaller \`text N pt\``;
  return { seen: `its word "${word}" is broken over two lines`, fix, rank: 1 };
}

function toldOf(f: Standing, lines: readonly string[], slide: { readonly w: number; readonly h: number } | null): Told | null {
  const foot = slide?.h ?? null;
  const text = plain(f);
  const size = f.size ?? 0;
  const own = arrowTold(f, lines) ?? brokenTold(f, lines);
  if (own !== null) return own;
  switch (kindOf(f)) {
    case "overflows": {
      if (size < SEEN) return null;
      const ways = / in\): (.+)$/u.exec(text)?.[1];
      return { seen: `its words run ${size.toFixed(2)} in past their box`, fix: ways ?? "give it a larger box, or its text a smaller size", rank: 1 };
    }
    case "words past an edge": {
      const side = /past the (\w+) edge/u.exec(text)?.[1] ?? "bottom";
      if (size < HAIR) return null;
      return { seen: `its words run ${size.toFixed(2)} in past the slide's ${side} edge`, fix: "move or narrow its box, or set its text smaller", rank: 1 };
    }
    case "past its band":
      return size < HAIR
        ? null
        : { seen: text.split("; ")[0]?.replace(/^words/u, "its words") ?? text, fix: afterSemi(text), rank: 1 };
    case "past its place":
      return { seen: text.slice(0, text.indexOf(": ")), fix: afterColon(text), rank: 1 };
    case "off an edge": {
      const side = /past the slide's (\w+) edge/u.exec(text)?.[1] ?? "right";
      if (size < SEEN) return null;
      return { seen: `it runs ${size.toFixed(2)} in past the slide's ${side} edge, which cuts it off`, fix: ontoSlide(lines[lineOfPiece(lines, pieceOf(f))] ?? "", side, slide), rank: 1 };
    }
    case "words unseen":
      return { seen: "a viewer can hardly read its words, in nearly the colour behind them", fix: afterColon(text), rank: 1 };
    case "under words":
    case "past the slide":
      return { seen: text.slice(0, text.indexOf(": ")), fix: afterColon(text), rank: 1 };
    case "empty placeholder":
      return { seen: "an empty placeholder, which a viewer sees as a gap", fix: "write its words, or say in your reply that it waits for them", rank: 3 };
    default: {
      if (text.startsWith("in front of ")) return frontTold(f, lines, foot);
      if (size < HAIR) return null;
      const [, front, w = "", h = "", clear = ""] = UNDER.exec(text) ?? [];
      return front === undefined ? overTold(f, lines, foot) : { seen: `${front} is drawn in front of its words and covers ${w} × ${h} in of them`, fix: `clear it: ${clear}`, rank: 1 };
    }
  }
}
const afterSemi = (text: string): string => text.slice(text.indexOf("; ") + 2);

/** The kinds of fault that words too long for their place are, each with the least of it that shows. */
const LONG: ReadonlyMap<string, number> = new Map([["overflows", SEEN], ["past its band", HAIR]]);

/** Whether another fault of the slide is the cause of this one: words too long for their place, a table past its own. */
function comesOf(f: Standing, over: ReadonlySet<string>): boolean {
  if (kindOf(f) === "past its place" || LONG.has(kindOf(f))) return false;
  const other = FRONT.exec(f.text)?.[2];
  return over.has(pieceOf(f)) || (other !== undefined && over.has(other));
}

/** The faults to hand over of a deck as a save left it, of those its last lines name. */
export function deckLeft(last: readonly FaultLine[], now: DeckBase): StillFault[] {
  const standing = last.flatMap((l) => l.of);
  const lineOf = new Map(last.flatMap((l) => l.of.map((f) => [f, l.text] as const)));
  const over = new Set(
    standing
      .filter((f) => kindOf(f) === "past its place" || (f.size ?? 0) >= (LONG.get(kindOf(f)) ?? Infinity))
      .map(pieceOf),
  );
  const size = slideSizeIn(now.files["deck.md"]);
  return standing.flatMap((f): StillFault[] => {
    if (comesOf(f, over)) return [];
    const lines = (now.files[f.file] ?? "").split("\n");
    const told = toldOf(f, lines, size);
    if (told === null) return [];
    const slide = now.slides.find((s) => s.anchor === f.anchor);
    const words = wordsOf(lines, pieceOf(f));
    const line = lineOfPiece(lines, pieceOf(f)) + 1 || f.line;
    const place = slide === undefined ? "the slide master" : `slide ${slide.number}`;
    return [
      {
        key: f.key,
        at: `${place}, ${named(nameOf(f), lines)}${words === "" ? "" : ` "${cut(words)}"`}`,
        seen: told.seen,
        fix: `In ${f.file} ${LINES_NAMED.test(told.fix) ? "" : `line ${line} `}${told.fix.replace(LINE_END, " at its end")}`,
        rank: told.rank,
        named: true,
        line: lineOf.get(f),
      },
    ];
  });
}
