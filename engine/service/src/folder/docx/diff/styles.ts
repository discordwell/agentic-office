// styles.md's style lines as a save reads them: a style's font, size, bold, italic and colour, space before and after,
// line spacing, keep with next, alignment, border and fill, changed on its line, become one set_paragraph on that
// style, named by a body paragraph of it; every paragraph of the style follows. The last line's file properties become
// a set_properties, and its languages another. Any other change is refused and the file put back.
import type { TextBlock } from "@agentic-office/contracts";
import type {
  FolderBase,
  FolderChange,
  FolderNote,
  FolderProblem,
} from "@agentic-office/contracts/folder";
import {
  LANGUAGE_TAGS,
  type AnchorId,
  type ParagraphBorder,
  type SetParagraph,
  type SetProperties,
} from "@agentic-office/types";
import { FILE_PROPERTIES, slotsOf } from "../../../core/index.ts";
import { isPropertiesLine, readProperties, SHOWN_PROPERTIES } from "../render/properties.ts";
import { BORDER_WORDS } from "../render/look-words.ts";
import { problem, readOnly } from "./problems.ts";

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
interface Row {
  readonly key: string;
  readonly style: string;
  readonly spacing: Spacing;
  readonly face: Face | null;
  /** Its text colour, upper-case hex; null when the line names none. */
  readonly ink: string | null;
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
const ROW = /^(no marker|#{1,9}|-|\[[^\]]+\])\s+(.*)$/u;
const FACE =
  /^(?:(.*\S) )?(\d+(?:\.\d+)?)((?: (?:bold|italic|underlined|struck through|superscript|subscript))*)$/u;
const INK = /^colour ([0-9A-Fa-f]{6})$/u;
/** The items of a list's line that are no look: its bullet or number. */
const LIST_ITEM = /^(list|numbered)( ⟨.*⟩)?$/u;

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
function rowsOf(text: string): Row[] {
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
    const left = items.filter((i) => !spacingWord(i, spacing));
    const ink = left.find((i) => INK.test(i));
    const at = left.findIndex((i) => i !== ink && !LIST_ITEM.test(i));
    const face = at < 0 ? null : faceOf(left[at] ?? "");
    const rest = left.filter((i, j) => i !== ink && (face === null || j !== at)).join(" · ");
    const color = ink === undefined ? null : (INK.exec(ink)?.[1] ?? "").toUpperCase();
    return [{ key, style, spacing, face, ink: color, rest, line: k + 1, text: raw }];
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
  "styles.md changes a style's look only: its font, size, bold and italic as <font> N bold, colour RRGGBB, N pt before, N pt after, line N, keep with next, keep lines together, centered, right-aligned or justified, boxed, top rule, bottom rule or left bar (with in RRGGBB), shaded RRGGBB on its line. Keep the rest as it was.";
const KEPT_BY_NONE = (style: string): string =>
  `No paragraph keeps the style ${style} through this save, so its spacing waits: save the body first, then its line here.`;
const TWO_LINES = (style: string, line: number): string =>
  `styles.md line ${line} spaces ${style} too, otherwise: a style's lines take one spacing, so write it the same on both.`;

type FormatChange = Extract<FolderChange, { c: "format" }>;

const lookKey = (r: Row): string => JSON.stringify([r.spacing, r.face, r.ink]);

export interface StylesDiff {
  readonly changes: readonly FormatChange[];
  readonly problems: readonly FolderProblem[];
  readonly notes?: readonly FolderNote[];
}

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
  if (
    now === undefined ||
    now.rest !== row.rest ||
    held === undefined ||
    !faceChange(row, now, {} as Op)
  )
    return problem(readOnly(SAID), at, now?.text ?? null, row.text);
  const op = changeOf(row, now, held?.anchor ?? ("" as AnchorId));
  if (op === null) return null;
  if (held === null) return problem(readOnly(KEPT_BY_NONE(row.style)), at, now.text, row.text);
  if (first === undefined) return { c: "format", anchor: op.anchor, at, ops: [op] };
  return lookKey(first) === lookKey(now)
    ? null
    : problem(readOnly(TWO_LINES(row.style, first.line)), at, now.text, row.text);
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
    .flatMap(({ block }) => ("text" in block && block.scope === "body" ? [block] : []))
    .sort((a, b) => Number(a.inCell !== null) - Number(b.inCell !== null));
  for (const row of rowsOf(was)) {
    const now = nowRows.find((r) => r.key === row.key && r.style === row.style);
    if (now?.text === row.text) continue;
    const out = rowOutcome(row, now, heldOf(texts, row.style, touched), spaced.get(row.style));
    if (out === null) continue;
    if ("c" in out) {
      if (now !== undefined) spaced.set(row.style, now);
      changes.push(out);
    } else problems.push(out);
  }
  const props = propertiesOutcome(was, text, texts[0]?.anchor);
  if (props !== null && "c" in props) changes.push(props);
  else if (props !== null) problems.push(props);
  return { changes, problems: [...problems, ...otherLines(was, text)], notes: byHandEdited(was, text) };
}

/** styles.md's line of the words set by hand, which ao writes from the body (render/styles.ts byHand). */
const BY_HAND = "Set by hand:";

/** A note where the agent changed or took out the "Set by hand:" line: ao's own, which the save writes anew. */
function byHandEdited(was: string, now: string): FolderNote[] {
  const at = (text: string): number => text.split("\n").findIndex((l) => l.startsWith(BY_HAND));
  const line = (text: string, k: number): string | undefined => text.split("\n")[k];
  const [a, b] = [at(was), at(now)];
  if (a < 0 || line(was, a) === line(now, b)) return [];
  return [{ note: "by_hand_kept", at: { file: STYLES_FILE, line: (b >= 0 ? b : a) + 1 } }];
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

const PROPS_SAID =
  "styles.md's last line sets the file's properties: write the new words between the quotes, and keep the rest of the line.";
const LANGUAGE_SAID =
  'A language is a tag such as "en-US" or "ja-JP": a language, then a region, as Word names them. Word keeps one for Latin, one for East Asian and one for complex-script text: name at most one of each, comma-separated.';

/**
 * The languages a properties line's new text names, where they differ from those it showed: undefined for none, null
 * for a text a save cannot take (not tags, or two of one kind).
 */
function newLanguages(was: string | undefined, now: string | undefined): string | null | undefined {
  if (now === undefined || now === was) return undefined;
  const after = LANGUAGE_TAGS.test(now) ? slotsOf(now) : null;
  if (after === null || typeof after === "string") return null;
  const before = was === undefined ? null : slotsOf(was);
  const same =
    before !== null &&
    typeof before !== "string" &&
    [...after].every(([s, t]) => before.get(s) === t);
  return same ? undefined : [...after.values()].join(", ");
}

/** The properties line's index and text, null when the file has none. */
function propertiesAt(text: string): { readonly k: number; readonly raw: string } | null {
  const lines = text.split("\n");
  const k = lines.findIndex(isPropertiesLine);
  return k < 0 ? null : { k, raw: lines[k] ?? "" };
}

/**
 * The last line's change: a set_properties of the file's properties it changed, and one of the language, which a
 * save writes in a batch of its own (plan/cut.ts); or the problem that refuses it.
 */
function propertiesOutcome(
  was: string,
  now: string,
  anchor: AnchorId | undefined,
): FormatChange | FolderProblem | null {
  const a = propertiesAt(was);
  const b = propertiesAt(now);
  if (a === null || b?.raw === a.raw) return null;
  const at = { file: STYLES_FILE, line: (b ?? a).k + 1 };
  const before = readProperties(a.raw) ?? {};
  const after = b === null ? null : readProperties(b.raw);
  const names = SHOWN_PROPERTIES.filter((n) => before[n] !== undefined);
  if (after === null || anchor === undefined || names.some((n) => after[n] === undefined))
    return problem(readOnly(PROPS_SAID), at, b?.raw ?? null, a.raw);
  const language = newLanguages(before.language, after.language);
  if (language === null) return problem(readOnly(LANGUAGE_SAID), at, b?.raw ?? null, a.raw);
  const op: { -readonly [K in keyof SetProperties]: SetProperties[K] } = { op: "set_properties" };
  for (const n of FILE_PROPERTIES) {
    const text = after[n];
    if (before[n] !== undefined && text !== undefined && text !== before[n]) op[n] = text;
  }
  const ops: SetProperties[] = [
    ...(Object.keys(op).length === 1 ? [] : [op]),
    ...(language === undefined ? [] : [{ op: "set_properties" as const, language }]),
  ];
  return ops.length === 0 ? null : { c: "format", anchor, at, ops };
}

/** The rendering's styles.md, each style line the save did not write (`unsaved`, by line) put back as the agent wrote
 * it in place of its style's line. */
export function keptStyles(rendered: string, agent: string, unsaved: ReadonlySet<number>): string {
  const mine = rowsOf(agent).filter((r) => unsaved.has(r.line));
  if (mine.length === 0) return rendered;
  const lines = rendered.split("\n");
  for (const r of rowsOf(rendered)) {
    const m = mine.find((x) => x.key === r.key && x.style === r.style);
    if (m !== undefined) lines[r.line - 1] = m.text;
  }
  return lines.join("\n");
}
