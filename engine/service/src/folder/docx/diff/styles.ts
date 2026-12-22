// styles.md's style lines as a save reads them: a style's font, size, bold, italic, colour and own languages, space
// before and after, line spacing, keep with next, alignment, border and fill, changed on its line, become one
// set_paragraph on that style, named by a body paragraph of it; every paragraph of the style follows. The last line's
// file properties become a set_properties, and its languages another (properties.ts). Any other change is refused and
// the file put back.
import { opIssues, type TextBlock } from "@agentic-office/contracts";
import type {
  FolderBase,
  FolderChange,
  FolderNote,
  FolderProblem,
  LineAt,
} from "@agentic-office/contracts/folder";
import { isLangWord, type Script } from "@agentic-office/contracts/marks";
import type { AnchorId, ParagraphBorder, SetParagraph } from "@agentic-office/types";
import { inMargin } from "../render/styles.ts";
import { atCommas } from "./commas.ts";
import { BORDER_WORDS, NOT_KEPT } from "../render/look-words.ts";
import { otherLines } from "./other-lines.ts";
import { ownLines, takenOutAt } from "./own-lines.ts";
import { problem, readOnly } from "./problems.ts";
import { propertiesOutcome } from "./properties.ts";
import { bothOf, FACE, faceOf, scriptFace, type Face } from "./style-face.ts";
import { againstUnsized, changeOf, faceChange, langSlip } from "./style-change.ts";
import { linesFor, lookKey, lookOnly, sameLine, sameWords, TWO_LOOKS } from "./style-lines.ts";
import { NO_PARAGRAPH, noSuchStyle, otherMargin, overUnseen } from "./style-waits.ts";

export const STYLES_FILE = "styles.md";

/** A style's paragraph look as its line says it; a word left out reads as the default. */
export interface Spacing {
  readonly before: number;
  readonly after: number;
  readonly line: number;
  readonly keep: boolean;
  readonly align: NonNullable<SetParagraph["align"]>;
  readonly border: ParagraphBorder;
  /** Upper-case hex, or "AUTO". */
  readonly color: string;
  /** Upper-case hex, or "none". */
  readonly shade: string;
  /** "page break before": the paragraph starts a new page. */
  readonly pageBreak?: boolean;
  /** "keep lines together": the paragraph's lines stay on one page. */
  readonly lines?: boolean;
}
/** A typeface for the letters of each script a line names one for. */
export type ScriptFaces = Readonly<Partial<Record<Script, string>>>;
export interface Row {
  readonly key: string;
  readonly style: string;
  readonly spacing: Spacing;
  /** The words of `spacing` the line has, without the defaults of those it leaves out. */
  readonly said: Written;
  readonly face: Face | null;
  /** The fonts it names for one script's letters each; {} where one serves all. */
  readonly fonts: ScriptFaces;
  /** Its text colour, upper-case hex; null when the line names none. */
  readonly ink: string | null;
  /** The languages its lang words name, in the line's order. */
  readonly langs: readonly string[];
  /** The words of the line that are not spacing, the line count left out. */
  readonly rest: string;
  readonly line: number;
  readonly text: string;
}

/** The alignment words a line says, by the alignment each sets; a cell paragraph's [ ] takes them too. */
export const ALIGNS: Readonly<Record<string, Spacing["align"]>> = {
  "left-aligned": "left",
  centered: "center",
  "right-aligned": "right",
  justified: "justify",
};
export const ROW: RegExp = /^(no marker|#{1,9}|-|\[[^\]]+\])\s+(.*)$/u;
const INK = /^colour ([0-9A-Fa-f]{6})$/u;
/** The items of a list's line that are no look: its bullet or number. */
export const LIST_ITEM: RegExp = /^(list|numbered)( ⟨.*⟩)?$/u;

const COUNT = /^\d+ lines?$/u;

/** What a line says of a style's paragraphs by leaving a word out. */
const PLAIN: Spacing = {
  before: 0,
  after: 0,
  line: 1,
  keep: false,
  align: "left",
  border: "none",
  color: "AUTO",
  shade: "none",
};

const KIND_OF: Readonly<Record<string, ParagraphBorder>> = Object.fromEntries(
  Object.entries(BORDER_WORDS).map(([kind, words]) => [words, kind as ParagraphBorder]),
);
const BORDER = new RegExp(
  `^(${Object.values(BORDER_WORDS).join("|")})(?: in ([0-9A-Fa-f]{6}))?$`,
  "u",
);

/** The words a line wrote, each into its field. */
export type Written = { -readonly [K in keyof Spacing]?: Spacing[K] };

/** One item of a line read into `s` as a border or a fill, true when it is one. */
function lookWord(item: string, s: Written): boolean {
  const border = BORDER.exec(item);
  if (border !== null) {
    s.border = KIND_OF[border[1] ?? ""] ?? "none";
    s.color = (border[2] ?? "auto").toUpperCase();
    return true;
  }
  const shade = /^shaded ([0-9A-Fa-f]{6})$/u.exec(item);
  if (shade !== null) s.shade = (shade[1] ?? "").toUpperCase();
  return shade !== null;
}

/** A line's or a style's paragraph starts a new page (w:pageBreakBefore). */
export const PAGE_BREAK = "page break before";
/** A line's or a style's paragraph keeps its lines on one page (w:keepLines). */
export const KEEP_LINES = "keep lines together";

/** One item of a line read into `s`, true when it is a spacing or look word (a line's own look reads these too). */
export function spacingWord(item: string, s: Written): boolean {
  if (lookWord(item, s)) return true;
  const pt = /^(\d+(?:\.\d+)?) pt (before|after)$/u.exec(item);
  if (pt !== null) {
    s[pt[2] === "before" ? "before" : "after"] = Number(pt[1]);
    return true;
  }
  const line = /^line (\d+(?:\.\d+)?)$/u.exec(item);
  if (line !== null) s.line = Number(line[1]);
  if (item === "keep with next") s.keep = true;
  if (item === NOT_KEPT) s.keep = false;
  if (item === PAGE_BREAK) s.pageBreak = true;
  if (item === KEEP_LINES) s.lines = true;
  const align = ALIGNS[item];
  if (align !== undefined) s.align = align;
  const kept = ["keep with next", NOT_KEPT, PAGE_BREAK, KEEP_LINES].includes(item);
  return line !== null || kept || align !== undefined;
}

const itemWord = (i: string): boolean =>
  [COUNT, INK, FACE, LIST_ITEM].some((form) => form.test(i)) ||
  faceOf(i) !== null ||
  isLangWord(i) ||
  scriptFace(i) !== null ||
  spacingWord(i, {});
/** The items of a style's line, parted by " · ", or by commas where each is one, "Georgia 26, 6 pt after". */
const itemsOf = (words: string): string[] =>
  words.split(" · ").flatMap((w) => atCommas(w, itemWord));

/** The style lines of styles.md: its heading, the table lines and "Set by hand" are no style's. */
export function rowsOf(text: string): Row[] {
  return text.split("\n").flatMap((raw, k) => {
    const m = ROW.exec(raw.trimEnd());
    if (m === null) return [];
    const key = m[1] ?? "";
    const items = itemsOf(m[2] ?? "").filter((i) => !COUNT.test(i));
    const tagged = key.startsWith("[");
    const style = tagged ? key.slice(1, -1) : (items.shift() ?? "");
    const said: Written = {};
    const langs = items.filter(isLangWord).map((i) => i.slice("lang ".length));
    const words = items.filter((i) => !isLangWord(i) && !spacingWord(i, said));
    const scripts = words.flatMap((i) => scriptFace(i) ?? []);
    const left = words.filter((i) => scriptFace(i) === null);
    const ink = left.find((i) => INK.test(i));
    const at = left.findIndex((i) => i !== ink && !LIST_ITEM.test(i));
    const own = at < 0 ? null : faceOf(left[at] ?? "");
    const sized = scripts.find((f) => f.size !== null);
    const mates = left.map((i, j) => (own === null || j === at ? null : bothOf(own, faceOf(i))));
    const mate = mates.findIndex((f) => f !== null);
    const face = mates[mate] ?? own ?? (sized === undefined ? null : { font: null, size: sized.size, marks: sized.marks });
    const fonts: ScriptFaces = Object.fromEntries(scripts.map((f) => [f.script, f.font]));
    const rest = left.filter((i, j) => i !== ink && (own === null || (j !== at && j !== mate))).join(" · ");
    const color = ink === undefined ? null : (INK.exec(ink)?.[1] ?? "").toUpperCase();
    return [{ key, style, spacing: { ...PLAIN, ...said }, said, face, fonts, ink: color, langs, rest, line: k + 1, text: raw }];
  });
}

/** styles.md as the base gives it; "" for a folder with none. */
export const stylesText = (base: FolderBase): string =>
  base.files.find((f) => f.path === STYLES_FILE)?.text ?? "";

/** A style's paragraph look as the base styles.md says it; null for a style it does not list. */
export const styleSpacing = (base: FolderBase, style: string): Spacing | null =>
  rowsOf(stylesText(base)).find((r) => r.style === style)?.spacing ?? null;

const TWO_LINES = (style: string, line: number): string =>
  `styles.md line ${line} spaces ${style} too, otherwise: a style's lines take one spacing, so write it the same on both.`;

const SHOWN = (style: string, line: number): string =>
  `styles.md line ${line} is the style ${style}'s: write its new look there, and delete this one.`;

type FormatChange = Extract<FolderChange, { c: "format" }>;
/** A change that makes paragraphs, a new table row's cells' among them. */
export type Making = Extract<FolderChange, { c: "inserted" | "rows" | "column" }>;

/** A paragraph this save gives a style: a base block's anchor, or one `insert` makes, "@k" or "@rRcC"; `at`: its line. */
export interface Given {
  readonly anchor: AnchorId;
  readonly at: LineAt;
  readonly insert?: Making;
}
/** A style's op that goes with the insert whose new block it names; `at`: the style's line in styles.md. */
export interface Into {
  readonly insert: Making;
  readonly op: SetParagraph;
  readonly at: LineAt;
}

export interface StylesDiff {
  readonly changes: readonly FormatChange[];
  readonly problems: readonly FolderProblem[];
  readonly notes?: readonly FolderNote[];
  readonly formats?: readonly Into[];
  /** The styles.md lines written through a paragraph this save gives their style, each with that paragraph's line. */
  readonly rides?: readonly Ride[];
}
interface Ride {
  readonly at: LineAt;
  readonly on: LineAt;
}

/** A body line's paragraph before a cell's, a cell's before a header's or footer's: the one a style's op names. */
const rank = (b: TextBlock): number => (inMargin(b) ? 2 : b.inCell !== null ? 1 : 0);

/** The first paragraph of `style` no body change touches; null when every one is touched, undefined with none. */
function heldOf(
  texts: readonly TextBlock[],
  style: string,
  touched: ReadonlySet<string>,
): TextBlock | null | undefined {
  const free = texts.find((b) => b.style === style && !touched.has(b.anchor));
  return free ?? (texts.some((b) => b.style === style) ? null : undefined);
}

/**
 * What one changed style line asks for: its op, or the problem that refuses it; null when only its count changed,
 * or another line of its style already spaces it alike. `first`: that line.
 */
function rowOutcome(
  shown: Row,
  typed: Row,
  held: AnchorId | undefined,
  first: Row | undefined,
): FormatChange | FolderProblem | null {
  const [row, now] = againstUnsized(shown, typed);
  const at = { file: STYLES_FILE, line: now.line };
  const slip = langSlip(row, now);
  if (slip !== null) return problem(readOnly(slip), at, now.text, row.text);
  if (!sameWords(row, now) || held === undefined || !faceChange(row, now))
    return problem(readOnly(lookOnly(row, now)), at, now.text, row.text);
  const op = changeOf(row, now, held);
  if (op === null) return null;
  // Its paragraph may be one the save makes, with no anchor yet: its measures are judged alone, here, so that the
  // lines it would go in with are written without it.
  const past = opIssues(op, 0).find((i) => !i.path.endsWith(".anchor"));
  if (past !== undefined)
    return problem(readOnly(`${past.problem}; it needs ${past.expected}.`), at, now.text, row.text);
  if (first === undefined) return { c: "format", anchor: op.anchor, at, ops: [op] };
  return lookKey(first) === lookKey(now)
    ? null
    : problem(readOnly(TWO_LINES(row.style, first.line)), at, now.text, row.text);
}

/** A style's change by its name, in place of the style of the paragraph its op names. */
const byName = (res: FormatChange, style: string): FormatChange => ({
  ...res,
  ops: res.ops.map((op) => (op.op === "set_paragraph" ? { ...op, ofStyle: style } : op)),
});

interface Added {
  readonly anyLine: Given | undefined;
  readonly problems: FolderProblem[];
  readonly changes: FormatChange[];
  readonly formats: Into[];
  readonly rides: Ride[];
  readonly notes: FolderNote[];
}

/**
 * A style's change through the paragraph this save gives it, which takes it after the body's lines take their styles
 * (plan/cut.ts), or by the style's name through any other (`anyLine`): a base paragraph's change names the style, a new
 * paragraph's op goes with its insert.
 */
function through(res: FormatChange, given: Given, style: string, out: Added): void {
  const named = res.ops.some((op) => op.op === "set_paragraph" && op.ofStyle !== undefined);
  // By its name through a paragraph the file has, it needs nothing of that paragraph's line.
  if (given.insert !== undefined || !named) out.rides.push({ at: res.at, on: given.at });
  if (given.insert === undefined) out.changes.push({ ...res, style });
  else
    for (const op of res.ops)
      if (op.op === "set_paragraph") out.formats.push({ insert: given.insert, op, at: res.at });
}

/**
 * A line typed for a style no line shows: read against the row the style would have (render/styles.ts unseenRows),
 * it changes the style through the paragraph this save first gives it, or by its name, as for an item of a list or
 * where no line takes it. What it leaves out stays as the style has it.
 */
function unseenOutcome(base: FolderBase, r: Row, given: Given | undefined, out: Added): void {
  const unseen = rowsOf(base.unseenRows?.get(r.style) ?? "")[0];
  const at = { file: STYLES_FILE, line: r.line };
  const on = given ?? out.anyLine;
  if (unseen === undefined || on === undefined) {
    const said = unseen === undefined ? noSuchStyle(r.style) : NO_PARAGRAPH;
    out.problems.push(problem(readOnly(said), at, r.text, null));
    return;
  }
  const res = rowOutcome({ ...unseen, line: r.line }, overUnseen(unseen, r), on.anchor, undefined);
  if (res === null) return;
  if (!("c" in res)) {
    out.problems.push(res);
    return;
  }
  through(given === undefined ? byName(res, r.style) : res, on, r.style, out);
  if (given === undefined) out.notes.push(...otherMargin(base, r.style, at));
}

/**
 * The lines no line of the file's styles.md stands for: one for a style another line shows is refused, naming that
 * line, which takes its look, as a second line typed for one no line shows is; the first for such a style changes it
 * through the paragraph this save gives it (unseenOutcome).
 */
function addedRows(
  base: FolderBase,
  [had, now]: readonly [readonly Row[], readonly Row[]],
  given: ReadonlyMap<string, Given>,
  out: Added,
): void {
  const typed = new Map<string, Row>();
  for (const r of now) {
    if (had.some((h) => sameLine(h, r))) continue;
    const at = { file: STYLES_FILE, line: r.line };
    // A style whose own line went: this one stands for it (style-lines.ts).
    const shown = had.some((h) => h.style === r.style)
      ? now.find((n) => n !== r && n.style === r.style)
      : typed.get(r.style);
    if (shown !== undefined)
      out.problems.push(problem(readOnly(SHOWN(r.style, shown.line)), at, r.text, null));
    else if (!had.some((h) => h.style === r.style)) {
      typed.set(r.style, r);
      unseenOutcome(base, r, given.get(r.style), out);
    }
  }
}

/**
 * The style changes styles.md asks for against the base's, or the problems that refuse it. `touched`: the paragraphs
 * this save's body changes delete, restyle or list, which cannot name their style's spacing: the op would land on the
 * style they take, or on no block. A style shows on one line per marker, as Normal on "no marker" and on "-": one op
 * spaces it, through a body line, else a cell's paragraph, as a style only cells use has its line (render/styles.ts).
 * `given`: the paragraph this save first gives each style, which spaces a style no kept paragraph has; `anyLine`: a
 * paragraph the body has once saved, through which a style that no such paragraph shows is changed by its name.
 */
export function diffStyles(
  base: FolderBase,
  text: string | undefined,
  touched: ReadonlySet<string> = new Set(),
  given: ReadonlyMap<string, Given> = new Map(),
  anyLine: Given | undefined = undefined,
): StylesDiff {
  const was = base.files.find((f) => f.path === STYLES_FILE)?.text;
  if (was === undefined || text === undefined || text === was) return { changes: [], problems: [] };
  const nowRows = rowsOf(text);
  const spaced = new Map<string, Row>();
  const notes = [...ownLines(was, text).notes];
  const out: Added = { anyLine, problems: [], changes: [], formats: [], rides: [], notes };
  const texts = [...base.blocks.values()]
    .flatMap(({ block }) =>
      "text" in block && (block.scope === "body" || inMargin(block)) ? [block] : [],
    )
    .sort((a, b) => rank(a) - rank(b));
  const had = rowsOf(was);
  for (const row of had) {
    const [now, ...others] = linesFor(row, nowRows, had);
    if (now === undefined) {
      const at = takenOutAt(was, text, row.line - 1);
      out.notes.push({ note: "style_line_back", at, style: row.style });
      continue;
    }
    if (now.text === row.text) continue;
    if (others.length > 0) {
      for (const r of [now, ...others])
        out.problems.push(
          problem(readOnly(TWO_LOOKS(row.style)), { file: STYLES_FILE, line: r.line }, r.text, null),
        );
      continue;
    }
    const held = heldOf(texts, row.style, touched);
    const own = held === null ? given.get(row.style) : undefined;
    const via = held === null ? (own ?? anyLine) : undefined;
    if (held === null && via === undefined) {
      const at = { file: STYLES_FILE, line: now.line };
      out.problems.push(problem(readOnly(NO_PARAGRAPH), at, now.text, row.text));
      continue;
    }
    const res = rowOutcome(row, now, (held ?? via)?.anchor, spaced.get(row.style));
    if (res === null) continue;
    if (!("c" in res)) {
      out.problems.push(res);
      continue;
    }
    spaced.set(row.style, now);
    if (via === undefined) out.changes.push(res);
    else through(own === undefined ? byName(res, row.style) : res, via, row.style, out);
  }
  addedRows(base, [had, nowRows], given, out);
  const props = propertiesOutcome(STYLES_FILE, was, text, texts[0]?.anchor);
  if (props !== null && "note" in props) out.notes.push(props);
  else if (props !== null && "c" in props) out.changes.push(props);
  else if (props !== null) out.problems.push(props);
  return {
    changes: out.changes,
    problems: [...out.problems, ...otherLines(was, text, had, nowRows)],
    notes: out.notes,
    formats: out.formats,
    rides: out.rides,
  };
}
