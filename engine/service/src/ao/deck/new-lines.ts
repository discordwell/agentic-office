// A new slide's lines at the left edge: which start a block of their own, a piece, a placeholder or the notes, and which
// are the words of the block above them. A placeholder is named as the layout names it, in capitals too. A common name
// for a place of words that the layout does not have, `text:` or `body:`, is the layout's one open place for them, and so
// are lines with no name under a title that has its words; any other name written like a place's starts a block of its
// own, which the slide then refuses by the places it has. A piece's own lines, a table's rows, what a chart, a drawing
// or a picture is given, are its own at whatever depth they are typed: a chart's `title:` is no slide's title.
import { isArrowLine } from "./arrow-line.ts";
import { chartDraft, chartLine } from "./parse-chart.ts";
import { holdsBox } from "./parse-line.ts";
import type { ReadAs } from "./tree.ts";

export interface Line {
  readonly n: number;
  readonly depth: number;
  readonly s: string;
}

/** A line of a slide's date, footer or number with no box, facts on it or none, which no layout's list of placeholders names. */
const FOOT = /^(?:date|footer|slide number)(?: *(?::|$)| · (?:text \d|words \S+ on ))/u;
const NAMED = /^(?:date|footer|slide number)$/u;
/** A placeholder's name, then its line's colon or its first fact: `content: `, `content · text 18 pt:`. */
const NAME = /^([A-Za-z][\w ]*?)(?::(?: |$)| · )/u;

/**
 * Whether a line at the left edge starts a block of a new slide: a piece, a new piece, notes, or a placeholder, its
 * layout's or another layout's, which the slide then refuses by name rather than take as words of the block above.
 */
export function startsBlock(s: string, places: ReadonlySet<string>): boolean {
  // A line that gives a box is a piece's line, never words of the block above: a copied date or footer line is one.
  if (/^[{#]|^(?:text box|table|chart|picture|pieces|drawing|notes)\b/u.test(s) || FOOT.test(s) || holdsBox(s) || isArrowLine(s)) return true;
  const name = /^([A-Za-z][\w ]*?)(?::| · )/u.exec(s)?.[1];
  return name !== undefined && places.has(name);
}

/** The names a person gives the place of a slide's words, whatever its layout calls it. */
const COMMON: ReadonlySet<string> = new Set(["text", "body", "bullets", "content", "subtitle"]);
/** The places that hold no words, or the slide's title. */
const NO_WORDS = /^(?:title|picture|chart|table|clip art|diagram|media|date|footer|slide number|header|slide image)(?: \d+)?$/u;
/** The lines a piece's block holds at the left edge, a chart's and a picture's. */
const PIECE_KEY = /^(?:alt|alt title|categories|legend|labels|text size|text colou?r|number format|values as|(?:second )?value axis|gridlines|data labels|axes|series|[\w ]+ axis title)$/u;

/** Whether a line starts with a name written as a layout writes a place's: one or two words in small letters, or numbered. */
function namesPlace(s: string): boolean {
  const name = NAME.exec(s)?.[1] ?? "";
  return /^[a-z]+(?: [a-z]+)?(?: \d+)?$/u.test(name) && !PIECE_KEY.test(name);
}

/** The pieces that hold lines of their own, none of them words: a group is what a drawing or a pieces block became. */
export type Holder = "table" | "chart" | "picture" | "drawing" | "pieces" | "group";
const HOLDER =
  /^(?:\{[a-z0-9]+\} )?(?!(?:text box|title|subtitle|notes)\b)(?:[A-Za-z][\w ]*(?: · [^:]*)?: |[A-Za-z][\w ]* · )?(table|chart|picture|drawing|pieces|group)\b/u;
const ALT = /^alt(?: title)?:/u;
const TITLE = /^title:/u;

/** What a line at the left edge starts that holds such lines, alone, in the placeholder it names or as the folder shows it. */
export const holderOf = (s: string): Holder | null => (HOLDER.exec(s)?.[1] ?? null) as Holder | null;

/** Whether a line sets something of such a piece, whatever else it could be: a chart's `title:` is named apart. */
export function setsOf(kind: Holder, s: string): boolean {
  if (ALT.test(s)) return true;
  if (kind === "table") return s.startsWith("|");
  if (kind === "drawing") return s.startsWith("<");
  if (kind === "pieces") return s.startsWith("- ");
  return kind === "chart" && !TITLE.test(s) && chartLine(chartDraft(), { n: 0, depth: 0, s });
}

/**
 * Reads the lines at the left edge under the pieces that hold them, asked of each line of a slide in its order, `next`
 * the line after it: the piece whose own line it is, null for any other. A `title:` under a chart with none is the
 * chart's where the slide has its title, or where more of the chart follows.
 */
export function ownLines(): (l: Line, next: string) => Holder | null {
  let [kind, titled, named]: [Holder | null, boolean, boolean] = [null, false, false];
  return (l, next) => {
    const title = kind === "chart" && !titled && TITLE.test(l.s);
    if (l.depth > 0) {
      titled ||= title;
      return null;
    }
    if (kind !== null && (setsOf(kind, l.s) || (title && (named || setsOf(kind, next))))) {
      titled ||= title;
      return kind;
    }
    if (/^(?:\{[a-z0-9]+\} )?title\b/u.test(l.s)) named = true;
    [kind, titled] = [holderOf(l.s), false];
    return null;
  };
}

type Layouts = Readonly<Record<string, readonly string[]>>;

/** What the lines at the left edge under a block's line are: its list, the notes, a piece's own lines, or none of these. */
type Under = "list" | "notes" | "piece" | "none";

function underOf(s: string): Under {
  if (/^notes\b/u.test(s)) return "notes";
  if (/^\{|^(?:text box|table|chart|picture|pieces|drawing)\b/u.test(s) || isArrowLine(s)) return "piece";
  const words = /^[^:]*:(.*)$/u.exec(s)?.[1]?.trim() ?? "";
  if (/^(?:table|chart|pieces|drawing)\b/u.test(words)) return "piece";
  return words === "" ? "list" : "none";
}

/** The place a line names by its layout's own name for it, whatever its capitals; null for none. */
const ownPlace = (name: string, own: readonly string[]): string | null =>
  own.find((p) => p === name) ?? own.find((p) => p === name.toLowerCase()) ?? null;

/** The layout's one place of words that no line of the slide names; null with none, or several. */
function openPlace(lines: readonly Line[], own: readonly string[]): string | null {
  const named = new Set(
    lines.flatMap((l) => (l.depth > 0 ? [] : [ownPlace(NAME.exec(l.s)?.[1] ?? "", own)])),
  );
  const open = own.filter((p) => !NO_WORDS.test(p) && !NAMED.test(p) && !named.has(p));
  return open.length === 1 ? (open[0] ?? null) : null;
}

/** The block the lines at the left edge stand under as they are read: the name its line writes, and what they are. */
interface Block {
  readonly name: string;
  readonly under: Under;
}

/** How a line at the left edge is read: `s`, the line that starts a block, or null for a line of the block above it. */
interface Read {
  readonly s: string | null;
  /** The name the line writes for the open place it is read as, null for none; undefined where it is read as written. */
  readonly typed?: string | null;
}

function readEdge(s: string, above: Block | null, open: string | null, own: readonly string[], all: ReadonlySet<string>): Read {
  const typed = NAME.exec(s)?.[1] ?? "";
  // A line under a block that has its words is no line of a list, so its capitals tell no name from words.
  const loose = above === null || above.under === "none";
  const mine = loose ? ownPlace(typed, own) : null;
  if (mine !== null) return { s: `${mine}${s.slice(typed.length)}` };
  const common = above?.under !== "notes" && COMMON.has(loose ? typed.toLowerCase() : typed) && !own.includes(typed);
  if (common && open !== null) return { s: `${open}${s.slice(typed.length)}`, typed };
  if (startsBlock(s, all)) return { s };
  if (own.length > 0 && (common || (loose && namesPlace(s)))) return { s };
  return loose && above?.name === "title" && open !== null ? { s: `${open}:`, typed: null } : { s: null };
}

/**
 * A new slide's lines with a list, items or notes written at the left edge under the block above them: each such line
 * and the lines after it go one level in, up to the next line that starts a block; and which were read as a place of
 * the layout by another name, or with none.
 */
export function underBlocks(
  lines: readonly Line[],
  layout: string,
  layouts: Layouts,
): { readonly lines: Line[]; readonly readAs: ReadAs[] } {
  const all = new Set(Object.values(layouts).flat());
  const own = layouts[layout] ?? [];
  const out: Line[] = [];
  const readAs: ReadAs[] = [];
  let open = openPlace(lines, own);
  let above: Block | null = null;
  let shift = 0;
  const mine = ownLines();
  for (const [i, l] of lines.entries()) {
    const read: Read = mine(l, lines[i + 1]?.s ?? "") !== null || l.depth > 0 ? { s: null } : readEdge(l.s, above, open, own, all);
    if (read.s !== null) {
      above = { name: NAME.exec(read.s)?.[1] ?? "", under: underOf(read.s) };
      shift = 0;
      out.push({ ...l, s: read.s });
    }
    if (read.typed !== undefined) {
      readAs.push({ line: l.n, typed: read.typed, place: open ?? "" });
      open = null;
    }
    if (read.s !== null && read.typed !== null) continue;
    if (l.depth === 0 && above !== null) shift = 1;
    out.push({ ...l, depth: l.depth === 1 && ALT.test(l.s) ? 1 : l.depth + shift });
  }
  return { lines: out, readAs };
}
