// styles.md's style lines as a save reads them: a style's font, size, bold, italic, colour and own languages, space
// before and after, line spacing, keep with next, alignment, border and fill, changed on its line, become one
// set_paragraph on that style, named by a body paragraph of it; every paragraph of the style follows. The last line's
// file properties become a set_properties, and its languages another (properties.ts). Any other change is refused and
// the file put back.
import type { TextBlock } from "@agentic-office/contracts";
import type { FolderBase, FolderChange, FolderNote, FolderProblem } from "@agentic-office/contracts/folder";
import { isLangWord, LANG_FORM, unreadLangWord } from "@agentic-office/contracts/marks";
import {
  LANGUAGE_TAGS,
  type AnchorId,
  type ParagraphBorder,
  type SetParagraph,
} from "@agentic-office/types";
import { languageSlot, type LanguageSlot } from "../../../core/styles/slots.ts";
import { isPropertiesLine } from "../render/properties.ts";
import { inMargin } from "../render/styles.ts";
import { BORDER_WORDS } from "../render/look-words.ts";
import { BY_HAND, byHandEdited } from "./by-hand.ts";
import { problem, readOnly } from "./problems.ts";
import { propertiesOutcome } from "./properties.ts";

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
/** A style's face as its line says it: "Georgia 14 bold", the font left out when the style names none. */
interface Face {
  readonly font: string | null;
  readonly size: number;
  readonly marks: readonly string[];
}
export interface Row {
  readonly key: string;
  readonly style: string;
  readonly spacing: Spacing;
  readonly face: Face | null;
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
  centered: "center",
  "right-aligned": "right",
  justified: "justify",
};
export const ROW: RegExp = /^(no marker|#{1,9}|-|\[[^\]]+\])\s+(.*)$/u;
const FACE =
  /^(?:(.*\S) )?(\d+(?:\.\d+)?)((?: (?:bold|italic|underlined|struck through|superscript|subscript))*)$/u;
const INK = /^colour ([0-9A-Fa-f]{6})$/u;
/** The items of a list's line that are no look: its bullet or number. */
export const LIST_ITEM: RegExp = /^(list|numbered)( ⟨.*⟩)?$/u;

function faceOf(item: string): Face | null {
  const m = FACE.exec(item);
  if (m === null) return null;
  const marks = (m[3] ?? "").trim();
  return {
    font: m[1] ?? null,
    size: Number(m[2]),
    marks: marks === "" ? [] : marks.replace("struck through", "struck_through").split(" "),
  };
}
const COUNT = /^\d+ lines?$/u;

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
  if (item === PAGE_BREAK) s.pageBreak = true;
  if (item === KEEP_LINES) s.lines = true;
  const align = ALIGNS[item];
  if (align !== undefined) s.align = align;
  const kept = item === "keep with next" || item === PAGE_BREAK || item === KEEP_LINES;
  return line !== null || kept || align !== undefined;
}

/** The style lines of styles.md: its first line, the table lines and "Set by hand" are no style's. */
export function rowsOf(text: string): Row[] {
  return text.split("\n").flatMap((raw, k) => {
    const m = k === 0 ? null : ROW.exec(raw.trimEnd());
    if (m === null) return [];
    const key = m[1] ?? "";
    const items = (m[2] ?? "").split(" · ").filter((i) => !COUNT.test(i));
    const tagged = key.startsWith("[");
    const style = tagged ? key.slice(1, -1) : (items.shift() ?? "");
    const spacing = {
      before: 0,
      after: 0,
      line: 1,
      keep: false,
      align: "left" as Spacing["align"],
      border: "none" as ParagraphBorder,
      color: "AUTO",
      shade: "none",
    };
    const langs = items.filter(isLangWord).map((i) => i.slice("lang ".length));
    const left = items.filter((i) => !isLangWord(i) && !spacingWord(i, spacing));
    const ink = left.find((i) => INK.test(i));
    const at = left.findIndex((i) => i !== ink && !LIST_ITEM.test(i));
    const face = at < 0 ? null : faceOf(left[at] ?? "");
    const rest = left.filter((i, j) => i !== ink && (face === null || j !== at)).join(" · ");
    const color = ink === undefined ? null : (INK.exec(ink)?.[1] ?? "").toUpperCase();
    return [{ key, style, spacing, face, ink: color, langs, rest, line: k + 1, text: raw }];
  });
}

/** A style's paragraph look as the base styles.md says it; null for a style it does not list. */
export function styleSpacing(base: FolderBase, style: string): Spacing | null {
  const text = base.files.find((f) => f.path === STYLES_FILE)?.text ?? "";
  return rowsOf(text).find((r) => r.style === style)?.spacing ?? null;
}

type Op = { -readonly [K in keyof SetParagraph]: SetParagraph[K] };

/** The face fields that take a style from `was` to `now` into `op`; false when a change is not one a save writes. */
function faceChange(was: Row, now: Row, op: Op): boolean {
  if (now.ink !== was.ink) op.color = now.ink ?? "000000";
  const a = was.face;
  const b = now.face;
  if (a === null || b === null) return (a === null) === (b === null);
  if (b.font !== a.font && b.font !== null) op.font = b.font;
  if (b.size !== a.size) op.size = b.size;
  for (const [mark, field] of [
    ["bold", "bold"],
    ["italic", "italic"],
  ] as const)
    if (a.marks.includes(mark) !== b.marks.includes(mark)) op[field] = b.marks.includes(mark);
  const other = (f: Face): string =>
    f.marks.filter((m) => m !== "bold" && m !== "italic").join(" ");
  return other(a) === other(b) && (b.font !== null || a.font === null);
}

/**
 * The languages line `now` names, one of each kind (core/styles/slots.ts): of two, the one line `was` did not name,
 * else the later, as of two spacing words the later.
 */
function languagesOf(was: Row, now: Row): string[] {
  const kept = now.langs.filter((t) => was.langs.includes(t));
  const bySlot = new Map<LanguageSlot, string>();
  for (const tag of [...kept, ...now.langs.filter((t) => !kept.includes(t))])
    bySlot.set(languageSlot(tag), tag);
  return [...bySlot.values()].sort();
}

/** The style's own languages as set_paragraph names them, its line gone from `was` to `now`; undefined if alike. */
function languageChange(was: Row, now: Row): string | null | undefined {
  const before = languagesOf(was, was);
  const after = languagesOf(was, now);
  if (before.join() === after.join()) return undefined;
  return after.length === 0 ? null : after.join(", ");
}

/** A lang word of line `now` that names no language tag, where `was` did not have it; null when there is none. */
function langSlip(was: Row, now: Row): string | null {
  const unread = now.rest.split(" · ").find(unreadLangWord);
  const fresh = now.langs.find((t) => !was.langs.includes(t) && !LANGUAGE_TAGS.test(t));
  const word = unread ?? (fresh === undefined ? undefined : `lang ${fresh}`);
  return word === undefined ? null : `${word} is not written: write ${LANG_FORM}.`;
}

/** The set_paragraph that takes a style from `was` to `now`, its fields only those that changed. */
function changeOf(row: Row, next: Row, anchor: TextBlock["anchor"]): SetParagraph | null {
  const was = row.spacing;
  const now = next.spacing;
  const op: Op = {
    op: "set_paragraph",
    anchor,
    toStyle: true,
  };
  faceChange(row, next, op);
  const language = languageChange(row, next);
  if (language !== undefined) op.language = language;
  if (now.before !== was.before) op.spaceBefore = now.before;
  if (now.after !== was.after) op.spaceAfter = now.after;
  if (now.line !== was.line) op.lineSpacing = now.line;
  if (now.keep !== was.keep) op.keepWithNext = now.keep;
  if ((now.pageBreak ?? false) !== (was.pageBreak ?? false))
    op.pageBreakBefore = now.pageBreak ?? false;
  if ((now.lines ?? false) !== (was.lines ?? false)) op.keepLines = now.lines ?? false;
  if (now.align !== was.align) op.align = now.align;
  if (now.border !== was.border || (now.border !== "none" && now.color !== was.color)) {
    op.border = now.border;
    if (now.border !== "none" && now.color !== "AUTO") op.borderColor = now.color;
  }
  if (now.shade !== was.shade) op.shade = now.shade;
  return Object.keys(op).length > 3 ? op : null;
}

const SAID =
  "styles.md changes a style's look only: its font, size, bold and italic as <font> N bold, colour RRGGBB, lang xx-XX, N pt before, N pt after, line N, keep with next, keep lines together, centered, right-aligned or justified, boxed, top rule, bottom rule or left bar (with in RRGGBB), shaded RRGGBB on its line. Keep the rest as it was.";
const KEPT_BY_NONE = (style: string): string =>
  `No paragraph the file had keeps the style ${style} through this save, and a new line takes a style's look only once saved, so this line waits for the save after the one that writes the body.`;
const TWO_LINES = (style: string, line: number): string =>
  `styles.md line ${line} spaces ${style} too, otherwise: a style's lines take one spacing, so write it the same on both.`;

const SHOWN = (style: string, line: number): string =>
  `styles.md line ${line} is the style ${style}'s: write its new look there, and delete this one.`;

type FormatChange = Extract<FolderChange, { c: "format" }>;

const lookKey = (r: Row): string => JSON.stringify([r.spacing, r.face, r.ink, languagesOf(r, r)]);

export interface StylesDiff {
  readonly changes: readonly FormatChange[];
  readonly problems: readonly FolderProblem[];
  readonly notes?: readonly FolderNote[];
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
  row: Row,
  now: Row | undefined,
  held: TextBlock | null | undefined,
  first: Row | undefined,
): FormatChange | FolderProblem | null {
  const at = { file: STYLES_FILE, line: now?.line ?? row.line };
  const slip = now === undefined ? null : langSlip(row, now);
  if (slip !== null) return problem(readOnly(slip), at, now?.text ?? null, row.text);
  if (
    now === undefined ||
    now.rest !== row.rest ||
    held === undefined ||
    !faceChange(row, now, {} as Op)
  )
    return problem(readOnly(SAID), at, now?.text ?? null, row.text);
  const op = changeOf(row, now, held?.anchor ?? ("" as AnchorId));
  if (op === null) return null;
  if (held === null) return problem(readOnly(KEPT_BY_NONE(row.style)), at, now.text, null);
  if (first === undefined) return { c: "format", anchor: op.anchor, at, ops: [op] };
  return lookKey(first) === lookKey(now)
    ? null
    : problem(readOnly(TWO_LINES(row.style, first.line)), at, now.text, row.text);
}

/**
 * The lines no line of the file's styles.md stands for, each refused: one for a style another line shows names that
 * line, which takes its look; one for a style no line shows waits, as its style has no paragraph the file had.
 */
function addedRows(had: readonly Row[], now: readonly Row[]): FolderProblem[] {
  const left = [...had];
  return now.flatMap((r) => {
    const k = left.findIndex((h) => h.key === r.key && h.style === r.style);
    if (k >= 0) {
      left.splice(k, 1);
      return [];
    }
    const at = { file: STYLES_FILE, line: r.line };
    if (!had.some((h) => h.style === r.style))
      return [problem(readOnly(KEPT_BY_NONE(r.style)), at, r.text, null)];
    // A style whose own line went: diffStyles refuses that line.
    const shown = now.find((n) => n !== r && n.style === r.style);
    if (shown === undefined) return [];
    return [problem(readOnly(SHOWN(r.style, shown.line)), at, r.text, null)];
  });
}

/**
 * The style changes styles.md asks for against the base's, or the problems that refuse it. `touched`: the paragraphs
 * this save's body changes delete, restyle or list, which cannot name their style's spacing: the op would land on the
 * style they take, or on no block. A style shows on one line per marker, as Normal on "no marker" and on "-": one op
 * spaces it, through a body line, else a cell's paragraph, as a style only cells use has its line (render/styles.ts).
 */
export function diffStyles(
  base: FolderBase,
  text: string | undefined,
  touched: ReadonlySet<string> = new Set(),
): StylesDiff {
  const was = base.files.find((f) => f.path === STYLES_FILE)?.text;
  if (was === undefined || text === undefined || text === was) return { changes: [], problems: [] };
  const nowRows = rowsOf(text);
  const changes: FormatChange[] = [];
  const spaced = new Map<string, Row>();
  const problems: FolderProblem[] = [];
  const texts = [...base.blocks.values()]
    .flatMap(({ block }) =>
      "text" in block && (block.scope === "body" || inMargin(block)) ? [block] : [],
    )
    .sort((a, b) => rank(a) - rank(b));
  const had = rowsOf(was);
  for (const row of had) {
    const now = nowRows.find((r) => r.key === row.key && r.style === row.style);
    if (now?.text === row.text) continue;
    const out = rowOutcome(row, now, heldOf(texts, row.style, touched), spaced.get(row.style));
    if (out === null) continue;
    if ("c" in out) {
      if (now !== undefined) spaced.set(row.style, now);
      changes.push(out);
    } else problems.push(out);
  }
  problems.push(...addedRows(had, nowRows));
  const props = propertiesOutcome(STYLES_FILE, was, text, texts[0]?.anchor);
  if (props !== null && "c" in props) changes.push(props);
  else if (props !== null) problems.push(props);
  return { changes, problems: [...problems, ...otherLines(was, text)], notes: byHandEdited(was, text) };
}

const OTHER_LINE =
  "Only a style's line here takes a change. A table's style and look go on its ⟦table⟧ line in the body, as [Table Grid · kept on one page], and words' font, size and colour on their own line, as [words]{<font> N pt}.";

/**
 * A changed line of styles.md that is no style's line nor the file's properties (a table's, the lines set by hand):
 * refused, not dropped.
 */
function otherLines(was: string, now: string): FolderProblem[] {
  const rowLines = (text: string): Set<number> => new Set(rowsOf(text).map((r) => r.line));
  const [a, b] = [was.split("\n"), now.split("\n")];
  const [ra, rb] = [rowLines(was), rowLines(now)];
  const skip = (l: string, k: number, rows: Set<number>): boolean =>
    k === 0 || rows.has(k + 1) || l.trim() === "" || isPropertiesLine(l) || l.startsWith(BY_HAND);
  const other = (lines: string[], rows: Set<number>): string[] =>
    lines.flatMap((l, k) => (skip(l, k, rows) ? [] : [l]));
  const [oa, ob] = [other(a, ra), other(b, rb)];
  const at = ob.findIndex((l, k) => l !== oa[k]);
  const k = at >= 0 ? at : ob.length < oa.length ? ob.length : -1;
  if (k < 0) return [];
  const line = b.indexOf(ob[k] ?? "") + 1;
  return [
    problem(
      readOnly(OTHER_LINE),
      { file: STYLES_FILE, line: line > 0 ? line : b.length },
      ob[k] ?? null,
      oa[k] ?? null,
    ),
  ];
}
