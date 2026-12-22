// Words whose colour is too close to what is behind them to read with ease: under 3 to 1 for large words, 18 pt or 14 pt
// bold and over, and under 4.5 to 1 for smaller ones (WCAG 2). deck.md names the deck's in one line, by the kind of
// piece and its colours, as they are the deck's own look; a piece has a ⚑ only where it sets its colours itself, and in
// colours pieces of its kind did not have at ao open, so it is a save's. Words over a picture or a gradient are judged
// on none, nor are a table's, whose cells' colours are not read here.
import type { PieceView } from "@agentic-office/contracts";
import type { FolderDeck, FolderPiece } from "@agentic-office/service/ao/deck";
import { contrast } from "@agentic-office/service/core/checks";
import { effectiveRun, type ColorContext, type DeckModel, type PieceModel } from "@agentic-office/service/core/pml";
import { shownOf, showing, type Ground } from "./behind.ts";
import type { SlideSaid } from "./bands.ts";
import type { SlideFit } from "./drawn.ts";
import type { DeckBase, Layout } from "./folder.ts";
import { slidesSaid } from "./say-inches.ts";

const LEAST = { large: 3, small: 4.5 } as const;
type Size = keyof typeof LEAST;

interface Ink {
  readonly rgb: string;
  readonly n: number;
  readonly size: Size;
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
}

/** The colours a piece's words and fields are drawn in, each with whether every word in it is large. */
function inksOf(deck: DeckModel, sf: SlideFit, path: readonly number[], p: PieceModel): Ink[] {
  const out = new Map<string, Ink>();
  p.text?.paragraphs.forEach((para, n) =>
    para.runs.forEach((r, j) => {
      const chars = r.kind === "field" ? 1 : r.kind === "text" ? r.text.trim().length : 0;
      if (chars === 0) return;
      try {
        const run = effectiveRun(deck, sf.slide, { piece: path }, n, j);
        const { rgb } = run.color;
        const had = out.get(rgb);
        const large = run.sizePt >= (run.bold ? 14 : 18) && had?.size !== "small";
        const set = run.from.color === "run" || run.from.color === "shape" || had?.set === true;
        out.set(rgb, { rgb, n: (had?.n ?? 0) + chars, size: large ? "large" : "small", set });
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
  return sf.all.flatMap(([p, path]) => {
    const [v, ground] = [viewOf(p), grounds.get(p)];
    const rgb = ground?.on.from === null ? ground.on.rgb : null;
    if (v === undefined || ground === undefined || rgb === null) return [];
    const inks = inksOf(deck, sf, path, p);
    const ink = inks.find((x) => contrast(x.rgb, rgb) < LEAST[x.size]);
    if (ink === undefined) return [];
    const [ratio, best] = [contrast(ink.rgb, rgb), showing(rgb, colors)];
    const words = ink.size === "large" ? "words this large" : "words this small";
    const flag =
      (ink.set || ground.on.here === true) && best.ratio >= LEAST[ink.size]
        ? `⚑ ${inks.length > 1 ? `its words in ${ink.rgb}` : "these words"} are hard to read, at ${ratio.toFixed(1)} to 1 against what is behind them where ${LEAST[ink.size]} to 1 is the least for ${words}: write \`words ${best.slot} on ${shownOf(ground.on)}\` in its line`
        : null;
    return [{ anchor: v.anchor, slide, look: `${kindOf(v)} ${ink.rgb} on ${rgb}`, ratio, size: ink.size, flag }];
  });
}

const keyOf = (f: Faint): string => `${f.look} ${f.size}`;
/** The looks of the faint words of a deck, by which a later save's are told from its own. */
export const faintLooks = (fs: readonly Faint[]): string[] => [...new Set(fs.map(keyOf))];

/** deck.md names at most this many looks, those on the most pieces first. */
const LOOKS = 6;

const HEAD =
  "Words hard to read by their colour, under 4.5 to 1 against what is behind them, or 3 to 1 at 18 pt, or 14 pt bold, and over: ";
const TAIL = ". Mend those your saves made; leave the deck's own as they are unless the request asks for it.";

/** deck.md's line of them; none where all its words read. */
export function faintLine(fs: readonly Faint[]): string[] {
  const looks = new Map<string, Faint[]>();
  for (const f of fs) looks.set(keyOf(f), [...(looks.get(keyOf(f)) ?? []), f]);
  if (looks.size === 0) return [];
  const rows = [...looks.values()].sort((a, b) => b.length - a.length);
  const slides = (own: readonly Faint[]): string => slidesSaid([...new Set(own.map((f) => f.slide))].sort((a, b) => a - b));
  const each = rows.slice(0, LOOKS).map((own) => `${own[0]?.look ?? ""} (${(own[0]?.ratio ?? 0).toFixed(1)} to 1) on ${slides(own)}`);
  const rest = rows.slice(LOOKS).flat();
  const more = rest.length === 0 ? [] : [`${rest.length} more pieces on ${slides(rest)}`];
  return [`${HEAD}${[...each, ...more].join("; ")}${TAIL}`];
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
  const said = `⚑ in these colours some words are hard to read, at under 3 to 1 against what is behind them, or 4.5 to 1 where they are small: ${made.join("; ")}: write a colour here that stands out more, or, where it must stay, \`words tx1 on …\` in those pieces' lines`;
  return [{ anchor: "theme.md", line: `- theme.md line ${line + 1}: ${said}` }];
}

/** The deck with the ⚑ of each piece whose faint words a save coloured: in a look its kind did not have at ao open. */
export function withFaint(x: FolderDeck, fs: readonly Faint[], atOpen: ReadonlySet<string> | null): FolderDeck {
  if (atOpen === null) return x;
  const flags = new Map(fs.flatMap((f) => (f.flag === null || atOpen.has(keyOf(f)) ? [] : [[f.anchor, f.flag] as const])));
  if (flags.size === 0) return x;
  const marked = (p: FolderPiece): FolderPiece => {
    const flag = p.unseen ?? flags.get(p.anchor);
    return { ...p, children: p.children.map(marked), ...(flag === undefined ? {} : { unseen: flag }) };
  };
  return { ...x, slides: x.slides.map((s) => ({ ...s, pieces: s.pieces.map(marked) })) };
}
