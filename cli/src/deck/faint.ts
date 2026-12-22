// Words whose colour is too close to what is behind them to read with ease: under 3 to 1 for large words, 18 pt or 14 pt
// bold and over, and under 4.5 to 1 for smaller ones (WCAG 2). deck.md names the deck's in one line, by the kind of
// piece and its colours, as they are the deck's own look; a piece has a ⚑ only where it sets its colours itself, and in
// colours pieces of its kind did not have at ao open, so it is a save's. Words over a picture or a gradient are judged
// on none. A table's are judged by its cells (faint-cells.ts).
import type { PieceView } from "@agentic-office/contracts";
import type { FolderDeck, FolderPiece } from "@agentic-office/service/ao/deck";
import { contrast } from "@agentic-office/service/core/checks";
import {
  effectiveRun,
  type ColorContext,
  type DeckModel,
  type PieceModel,
  type TextAt,
  type TextBody,
} from "@agentic-office/service/core/pml";
import type { Box } from "@agentic-office/types";
import { inkOver, shownOf, showing, type Ground } from "./behind.ts";
import type { SlideSaid } from "./bands.ts";
import type { SlideFit } from "./drawn.ts";
import type { DeckBase, Layout } from "./folder.ts";
import { slidesSaid } from "./say-inches.ts";

export const LEAST = { large: 3, small: 4.5 } as const;
type Size = keyof typeof LEAST;

interface Ink {
  readonly rgb: string;
  readonly n: number;
  readonly size: Size;
  /** The size of its largest word. */
  readonly pt: number;
  /** A run or the piece sets it, where a title in its layout's colour does not. */
  readonly set: boolean;
}

export interface Faint {
  readonly anchor: string;
  readonly slide: number;
  /** The kind of piece, its words' colour and what they are on, as deck.md names them together. */
  readonly look: string;
  readonly ratio: number;
  readonly size: Size;
  /** The piece's ⚑, were its colours a save's; null where they are its layout's or no theme colour reads better. */
  readonly flag: string | null;
  /** The colour of a piece of its kind, size and row or column on the slide, which reads: it is dimmed beside that one. */
  readonly lit?: string | undefined;
  /** The cells of a table it is, in place of a flag, which names all of the table's at once. */
  readonly cells?: FaintCells;
}

/** Cells of a table by their entry on its line, `row 2` or `{anchor}`, and the theme colour that reads there. */
export interface FaintCells {
  readonly entry: string;
  /** Each as an entry of its own, `{anchor}`. */
  readonly each: readonly string[];
  readonly slot: string;
  /** They have no fill, and stand on what is behind the table. */
  readonly bare: boolean;
}

/** The colours a body's words and fields are drawn in, over `behind` where that is known, each with whether every word in it is large. */
export function inksOf(deck: DeckModel, sf: SlideFit, at: TextAt, body: TextBody | null, behind: string | null = null): Ink[] {
  const out = new Map<string, Ink>();
  body?.paragraphs.forEach((para, n) =>
    para.runs.forEach((r, j) => {
      const chars = r.kind === "field" ? 1 : r.kind === "text" ? r.text.trim().length : 0;
      if (chars === 0) return;
      try {
        const run = effectiveRun(deck, sf.slide, at, n, j);
        const rgb = inkOver(run.color.rgb, "props" in r ? r.props.color : null, behind);
        const had = out.get(rgb);
        const large = run.sizePt >= (run.bold ? 14 : 18) && had?.size !== "small";
        const set = run.from.color === "run" || run.from.color === "shape" || had?.set === true;
        out.set(rgb, { rgb, n: (had?.n ?? 0) + chars, size: large ? "large" : "small", pt: Math.max(had?.pt ?? 0, run.sizePt), set });
      } catch {
        // A run the chain cannot reach is left out: its colour is not known here.
      }
    }),
  );
  return [...out.values()].sort((a, b) => b.n - a.n);
}

const KINDS: Readonly<Record<string, string>> = { content: "content", body: "body text", date: "dates", "text box": "text boxes" };
const kindOf = (v: PieceView): string => {
  const one = v.placeholder ?? v.label;
  return KINDS[one] ?? `${one}s`;
};

/** Slide `slide`'s pieces whose words are hard to read by colour. */
export function faintOn(
  deck: DeckModel,
  slide: number,
  sf: SlideFit,
  colors: ColorContext,
  grounds: ReadonlyMap<PieceModel, Ground>,
  viewOf: (m: PieceModel) => PieceView | undefined,
): Faint[] {
  const worded = sf.all.flatMap(([p, path]) => {
    const [v, ground] = [viewOf(p), grounds.get(p)];
    const rgb = ground?.on.from === null ? ground.on.rgb : null;
    if (v === undefined || ground === undefined || rgb === null) return [];
    return [{ v, ground, rgb, kind: kindOf(v), box: p.box, inks: inksOf(deck, sf, { piece: path }, p.text, rgb) }];
  });
  return worded.flatMap((x) => {
    const { v, ground, rgb, inks } = x;
    const ink = inks.find((x) => contrast(x.rgb, rgb) < LEAST[x.size]);
    if (ink === undefined) return [];
    const [ratio, best] = [contrast(ink.rgb, rgb), showing(rgb, colors)];
    const words = ink.size === "large" ? "words this large" : "words this small";
    const flag =
      (ink.set || ground.on.here === true) && best.ratio >= LEAST[ink.size]
        ? `⚑ ${inks.length > 1 ? `its words in ${ink.rgb}` : "these words"} are hard to read, at ${ratio.toFixed(1)} to 1 against what is behind them where ${LEAST[ink.size]} to 1 is the least for ${words}: write \`words ${best.slot}\` in its line`
        : null;
    return [{ anchor: v.anchor, slide, look: `${x.kind} ${ink.rgb} on ${rgb}`, ratio, size: ink.size, flag, lit: litBeside(x, worded) }];
  });
}

/** A piece's words as they stand on the slide. */
export interface Worded {
  readonly kind: string;
  readonly box: Box;
  readonly rgb: string;
  readonly inks: readonly Ink[];
}
/** Two boxes' edges that line up, or sizes that are the same: within 0.05 in. */
const same = (a: number, b: number): boolean => Math.abs(a - b) < 45_720;

/** The colour of the words of a piece like `x` that read, where `x`'s do not: in its row or column, as wide and as large. */
export function litBeside(x: Worded, all: readonly Worded[]): string | undefined {
  const [main] = x.inks;
  if (main === undefined || contrast(main.rgb, x.rgb) >= LEAST[main.size]) return undefined;
  const twin = all.find(
    (y) =>
      y.kind === x.kind &&
      y.inks[0]?.pt === main.pt &&
      same(y.box.w, x.box.w) &&
      (same(y.box.x, x.box.x) || same(y.box.y, x.box.y)) &&
      y.inks.every((i) => contrast(i.rgb, y.rgb) >= LEAST[i.size]),
  );
  return twin?.inks[0]?.rgb;
}

const keyOf = (f: Faint): string => `${f.look} ${f.size}`;
/** The words' colour and what they are on, whatever the kind of piece. */
const pairOf = (f: Pick<Faint, "look">): string => /\w{6} on \w{6}$/u.exec(f.look)?.[0] ?? f.look;
/** The looks of the faint words of a deck, by which a later save's are told from its own. */
export const faintLooks = (fs: readonly Faint[]): string[] => [...new Set(fs.map(keyOf))];

/** deck.md names at most this many looks, those on the most pieces first. */
const LOOKS = 6;

const HEAD =
  "Words hard to read by their colour, under 4.5 to 1 against what is behind them, or 3 to 1 at 18 pt, or 14 pt bold, and over: ";
const TAIL = ". Mend those your saves made; leave the deck's own as they are unless the request asks for it.";

const DIMMED = "The deck sets the piece a slide speaks of apart by dimming those like it: ";

/** Each look with its slides, those on the most pieces first; `say` words one. */
function looksSaid(fs: readonly Faint[], say: (f: Faint) => string): string {
  const looks = new Map<string, Faint[]>();
  for (const f of fs) looks.set(keyOf(f), [...(looks.get(keyOf(f)) ?? []), f]);
  const rows = [...looks.values()].sort((a, b) => b.length - a.length);
  const slides = (own: readonly Faint[]): string => slidesSaid([...new Set(own.map((f) => f.slide))].sort((a, b) => a - b));
  const each = rows.slice(0, LOOKS).flatMap((own) => (own[0] === undefined ? [] : [`${say(own[0])} on ${slides(own)}`]));
  const rest = rows.slice(LOOKS).flat();
  return [...each, ...(rest.length === 0 ? [] : [`${rest.length} more pieces on ${slides(rest)}`])].join("; ");
}

/**
 * deck.md's lines of them, none where all its words read. `atOpen`: what the deck had then, null before its first open.
 * Pieces it dims beside others are named as its design, and in a deck made in the look of another the colours of that
 * one (faint-pairs.ts) are named nowhere.
 */
export function faintLines(fs: readonly Faint[], atOpen: ReadonlySet<string> | null): string[] {
  const own = (f: Faint): boolean => atOpen === null || atOpen.has(keyOf(f));
  const left = fs.filter((f) => atOpen?.has(pairOf(f)) !== true);
  const dimmed = left.filter((f) => f.lit !== undefined && own(f));
  const hard = left.filter((f) => !dimmed.includes(f));
  const at = (f: Faint): string => `${f.look} (${f.ratio.toFixed(1)} to 1)`;
  const pair = (f: Faint): string => f.look.replace(/(\w{6}) on \w{6}$/u, `${f.lit ?? ""}, the dimmed ones $1,`);
  return [
    ...(dimmed.length === 0 ? [] : [`${DIMMED}${looksSaid(dimmed, pair)}.`]),
    ...(hard.length === 0 ? [] : [`${HEAD}${looksSaid(hard, at)}${TAIL}`]),
  ];
}

const COLOURS = /^colours: .*$/u;

/**
 * The answer's ⚑ of a save that changed a theme's colours: what deck.md now names and did not before it. The pieces are
 * on slides the save did not write, and a title in its layout's colour has no ⚑ of its own.
 */
export function faintByTheme(base: DeckBase, disk: Layout): SlideSaid[] {
  const [was, now] = [base.files["theme.md"] ?? "", disk.files.get("theme.md")?.text ?? ""].map((t) => t.split("\n"));
  const line = (now ?? []).findIndex((l) => COLOURS.test(l) && !(was ?? []).includes(l));
  if (line < 0) return [];
  const looks = (deck: string): string[] => {
    const said = deck.split("\n").find((l) => l.startsWith(HEAD));
    return said === undefined ? [] : said.slice(HEAD.length, -TAIL.length).split("; ");
  };
  const had = new Set(looks(base.files["deck.md"] ?? "").map((l) => l.split(" (")[0]));
  const made = looks(disk.files.get("deck.md")?.text ?? "").filter((l) => !had.has(l.split(" (")[0]));
  if (made.length === 0) return [];
  const said = `⚑ in these colours some words are hard to read, at under 3 to 1 against what is behind them, or 4.5 to 1 where they are small: ${made.join("; ")}: write a colour here that stands out more, or, where it must stay, \`words tx1\` in those pieces' lines`;
  return [{ anchor: "theme.md", line: `- theme.md line ${line + 1}: ${said}` }];
}

const CELL_TEXT = "cell text ";

/** The ⚑ of a table's cells whose words are hard to read, with the entries that mend them beside its own. */
function cellsFlag(p: FolderPiece, fs: readonly Faint[]): string {
  const made = fs.flatMap((f) => (f.cells === undefined ? [] : [{ ...f, cells: f.cells }]));
  const gone = new Set(made.flatMap((f) => [f.cells.entry, ...f.cells.each]));
  const had = p.facts.find((f) => f.startsWith(CELL_TEXT))?.slice(CELL_TEXT.length).split(", ") ?? [];
  const entries = [...had.filter((e) => !gone.has(/^(?:row \d+|\S+)/u.exec(e)?.[0] ?? "")), ...made.map((f) => `${f.cells.entry} ${f.cells.slot}`)];
  const each = made.map((f) => `${f.cells.entry} (${f.look.replace(/^table cells /u, "")}, ${f.ratio.toFixed(1)} to 1)`);
  return `⚑ the words of ${each.join(", ")} are hard to read on ${made.some((f) => f.cells.bare) ? "what is behind them" : "their fill"}, where 3 to 1 is the least for words of 18 pt, or 14 pt bold, and over, and 4.5 to 1 for smaller ones: write \`${CELL_TEXT}${entries.join(", ")}\` in its line`;
}

/**
 * The deck with the ⚑ of each piece whose faint words a save coloured: in a look its kind did not have at ao open, and in
 * colours no slide has of the deck this one is like (faint-pairs.ts).
 */
export function withFaint(x: FolderDeck, fs: readonly Faint[], atOpen: ReadonlySet<string> | null): FolderDeck {
  if (atOpen === null) return x;
  const made = fs.filter((f) => (f.flag !== null || f.cells !== undefined) && !atOpen.has(keyOf(f)) && !atOpen.has(pairOf(f)));
  const flags = new Map(made.map((f) => [f.anchor, f.flag] as const));
  if (flags.size === 0) return x;
  const marked = (p: FolderPiece): FolderPiece => {
    const own = flags.get(p.anchor);
    const flag = p.unseen ?? (own === null ? cellsFlag(p, made.filter((f) => f.anchor === p.anchor)) : own);
    return { ...p, children: p.children.map(marked), ...(flag === undefined ? {} : { unseen: flag }) };
  };
  return { ...x, slides: x.slides.map((s) => ({ ...s, pieces: s.pieces.map(marked) })) };
}
