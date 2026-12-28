// A paired block line against its base line: its [META], marker and label, then its text. A style tag, a heading
// level or a list change is a format operation; a fact in [META] or a computed label is the document's and is
// refused when changed. A line with a refused part saves nothing, and every problem of the line carries one line
// to write.
import type { TextBlock } from "@agentic-office/contracts";
import type {
  FolderChange,
  FolderNote,
  FolderProblem,
  LineFaces,
} from "@agentic-office/contracts/folder";
import {
  isFaceWord,
  isLangWord,
  isParaLookWord,
  tokensMatchText,
  type EquationPart,
  type FaceOf,
} from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp, SetList } from "@agentic-office/types";
import type { Makes } from "./copies.ts";
import { LIKE, metaFace, printFace, restoredOps, shownFaces } from "./faces.ts";
import { blockText, type BlockLine, type BlockParts } from "./line.ts";
import { formatRefusal, problem, readOnly, type Refusal } from "./problems.ts";
import type { LookFields } from "./looks.ts";
import { spacingWord } from "./styles.ts";
import { markOps, wordless } from "./mark-look.ts";
import { diffText, withTrail, type TextDiff } from "./text.ts";

/** What set_list is told beside its anchor: a list to join, or a new list's kind and typed numbers, at a level. */
export type ListFields = Pick<
  SetList,
  "like" | "kind" | "level" | "numbers" | "outline" | "form" | "fresh"
>;

/** The words [META] holds that are facts the folder shows, not a style. */
export const FACTS: ReadonlySet<string> = new Set(["all hidden", "other formatting"]);
/** A style name of a heading level or the Title. */
export const HEADING_TAG: RegExp = /^(?:heading [1-9]|title)$/iu;
const OTHER = "other formatting";

export interface BlockContext {
  readonly expressible: ReadonlySet<DocOp["op"]>;
  /** The style a line of this marker key has with no tag. */
  readonly defaultStyle: (key: string) => string | undefined;
  /** The style the document's headings of a level have. */
  readonly headingStyle: (level: number) => string;
  /** How a paragraph turned into an item of `level` joins a list; null when it cannot. */
  readonly listOf: (level: number) => ListFields | null;
  /** The item's line typed its number in another form: it leaves its list for one in that form (lists.ts). */
  readonly reform?: boolean;
  /** Atoms the agent's lines hold as often as the base's (atomRefusal). */
  readonly elsewhere: ReadonlySet<string>;
  /** The tokens a save makes on these lines (TextInput.copies). */
  readonly copies: Makes;
  /** A block's equations, as the parts of their forms (FolderBase.equations). */
  readonly equations: (anchor: AnchorId) => readonly (readonly EquationPart[] | null)[];
  /** New words carry the marks the line gives them (FolderSwitches.newWordMarks). */
  readonly typedMarks: boolean;
  /** A row whose state changes keeps its cells' look (FolderSwitches.onlyAsked). */
  readonly onlyAsked: boolean;
  /** A block's faces where the folder shows them (render/faces.ts). */
  readonly faces?: (anchor: AnchorId) => LineFaces | undefined;
  /** What the save's words on the table's line give each cell's paragraph, one it adds too (looks.ts cellsLook). */
  readonly cells?: LookFields;
}
export interface Outcome {
  readonly changes: FolderChange[];
  readonly problems: FolderProblem[];
  readonly notes: FolderNote[];
}

/** A line's style tag: the first word of its [ ] that is no fact, face word, look word, or like. */
export const tagOf = (meta: readonly string[]): string | null =>
  meta.find(
    (m) =>
      !FACTS.has(m) && !isFaceWord(m) && !isParaLookWord(m) && !spacingWord(m, {}) && !LIKE.test(m),
  ) ?? null;
const factsOf = (meta: readonly string[]): string => meta.filter((m) => FACTS.has(m)).join(" · ");
/** The marker of a line, as a style's line names it: "" for none, "##", "-" for an item of any level. */
export const keyOf = (p: Pick<BlockParts, "marker">): string =>
  p.marker === null ? "" : p.marker.m === "heading" ? "#".repeat(p.marker.level) : "-";

function styleOf(p: BlockParts, ctx: BlockContext): string | undefined {
  const tag = tagOf(p.meta) ?? ctx.defaultStyle(keyOf(p));
  if (tag !== undefined) return tag;
  return p.marker?.m === "heading" ? ctx.headingStyle(p.marker.level) : undefined;
}

/** The style a save gives a line; no name where the list it joins gives it one. */
export interface StyleTaken {
  readonly style?: string;
}

/** The style the save gives a line whose tag or marker it changes; null where the line keeps the one it had. */
export function styleTaken(was: BlockLine, now: BlockLine, ctx: BlockContext): StyleTaken | null {
  const style = styleOf(now, ctx);
  const item = (l: BlockLine): boolean => l.marker?.m === "item";
  if (style === styleOf(was, ctx) && item(was) === item(now)) return null;
  return style === undefined || (item(now) && !item(was)) ? {} : { style };
}

/** The operations a changed tag or marker asks for: a style, then the list. */
function partOps(a: AnchorId, was: BlockParts, now: BlockParts, ctx: BlockContext): DocOp[] | null {
  const ops: DocOp[] = [];
  const wasItem = was.marker?.m === "item" ? was.marker.level : null;
  const isItem = now.marker?.m === "item" ? now.marker.level : null;
  const style = styleOf(now, ctx);
  // A paragraph made an item with no tag takes the look set_list gives it, as Word's list buttons do.
  const listLook = wasItem === null && isItem !== null && tagOf(now.meta) === null;
  if (style !== styleOf(was, ctx) && !(style === undefined && listLook)) {
    if (style === undefined) return null;
    ops.push({ op: "set_style", anchor: a, style });
  }
  if (wasItem !== null && isItem === null) ops.push({ op: "set_list", anchor: a, remove: true });
  else if (isItem !== null && (wasItem === null || ctx.reform === true)) {
    const list = ctx.listOf(isItem);
    if (list === null) return null;
    ops.push({ op: "set_list", anchor: a, ...list });
  } else if (wasItem !== null && isItem !== null && wasItem !== isItem)
    ops.push({ op: "set_list", anchor: a, level: isItem - 1 });
  return ops;
}

function partWords(was: BlockParts, now: BlockParts): string {
  if (tagOf(was.meta) !== tagOf(now.meta))
    return `The style tag was changed from [${tagOf(was.meta) ?? "none"}] to [${tagOf(now.meta) ?? "none"}].`;
  if (was.marker?.m === "heading" && now.marker?.m === "heading")
    return `The heading level was changed from ${was.marker.level} to ${now.marker.level}.`;
  return "The line's marker was changed.";
}

export function diffBlock(
  b: TextBlock,
  was: BlockLine,
  now: BlockLine,
  ctx: BlockContext,
): Outcome {
  const a = b.anchor;
  // A line with no words has no runs to clear: its mark's own look goes with the words taken off (mark-look.ts).
  const clears =
    clearsLook(was, now) &&
    !(wordless(was) && wordless(now)) &&
    ctx.expressible.has("format_runs");
  const { refused, fix, typed } = partChecks(was, now, clears);
  const asked = partOps(a, was, { ...now, meta: fix.meta }, ctx);
  let ops = asked ?? [];
  if (asked === null || ops.some((o) => !ctx.expressible.has(o.op))) {
    refused.push(formatRefusal(partWords(was, now)));
    fix.meta = was.meta;
    fix.marker = was.marker;
    fix.label = was.label;
    ops = [];
  }
  const { text, print } = faceText(a, was, now, ctx);
  refused.push(...text.refused);
  // An emptied hidden paragraph would read back without its [all hidden] fact; its line goes whole.
  const emptied = was.meta.includes("all hidden") && text.text?.after === "";
  if (emptied)
    refused.push(readOnly("A hidden paragraph is not emptied; delete its line to delete it."));
  if (refused.length > 0) {
    const kept = emptied ? { ...fix, text: was.text } : { ...fix, text: text.instead };
    const instead = blockText(a, kept, emptied ? undefined : print);
    const wrote = blockText(a, now);
    return {
      changes: [],
      problems: refused.map((r) => problem(r, now.at, wrote, instead)),
      notes: [],
    };
  }
  const changes: FolderChange[] = [];
  const after =
    text.text === null ? b.text : withTrail(b.text, text.text.after, tokensMatchText(was.text));
  if (text.text !== null && after !== b.text)
    changes.push({
      c: "text",
      anchor: a,
      at: now.at,
      before: b.text,
      after,
      exact: text.text.exact,
      ...(text.marks.length === 0 ? {} : { marks: text.marks }),
      ...(text.fields.length === 0 ? {} : { fields: text.fields }),
      ...(text.words.length === 0 ? {} : { words: text.words }),
    });
  const cleared = clears || dropsOnHeading(ops, text.ops);
  const all = [
    ...(cleared
      ? [...clearOps(a, ops, now, clears), ...text.ops.flatMap(besideClear)]
      : [...ops, ...text.ops]),
    ...(ctx.expressible.has("format_runs") ? markOps(a, was, now, ctx.faces?.(a), cleared) : []),
  ];
  if (all.length > 0) changes.push({ c: "format", anchor: a, at: now.at, ops: all });
  const computed: FolderNote[] =
    typed === null ? [] : [{ note: "label_computed", at: now.at, typed, now: was.label }];
  return { changes, problems: [], notes: [...computed, ...text.notes] };
}

/**
 * A line whose hand-set look is taken off clears its runs' own properties, then the marks it shows go back:
 * [other formatting] taken off, or every face word of its [ ], as a whole line's look is cleared in Word, so a
 * style it takes gives its own bold and size. A language is no look: taken off, it alone goes.
 */
function clearsLook(was: BlockLine, now: BlockLine): boolean {
  const faced = (meta: readonly string[]): boolean =>
    meta.some((w) => isFaceWord(w) && !isLangWord(w));
  const other = was.meta.includes(OTHER) && !now.meta.includes(OTHER);
  return other || (faced(was.meta) && !faced(now.meta));
}

/**
 * A line's text against its base, each text with the face it shows (diff/faces.ts): its line's own face words under
 * its span's, so a face changed on the line or on its words is a format of those words. `print` writes a refused
 * line's text back with its spans.
 */
function faceText(
  a: AnchorId,
  was: BlockLine,
  now: BlockLine,
  ctx: BlockContext,
): { readonly text: TextDiff; readonly print: FaceOf } {
  const style = ctx.faces?.(a)?.style ?? {};
  const own = metaFace(now.meta);
  const text = diffText({
    anchor: a,
    at: now.at,
    base: shownFaces(was.text, metaFace(was.meta), style),
    now: shownFaces(now.text, own, style),
    expressible: ctx.expressible,
    elsewhere: ctx.elsewhere,
    copies: ctx.copies,
    equations: ctx.equations(a),
    typedMarks: ctx.typedMarks,
  });
  return { text, print: printFace(own, style) };
}

/**
 * A line given a heading style whose words drop a mark they had: its runs' own look goes, as Word takes it off a
 * paragraph it gives a style, so a word written plain draws as the style does, a style new to the document as the
 * save sets its look (core/ops/first-look.ts). Taking the mark off by hand would turn it off under a style that
 * gives it.
 */
function dropsOnHeading(ops: readonly DocOp[], textOps: readonly DocOp[]): boolean {
  const style = ops.find((o) => o.op === "set_style")?.style;
  const dropped = textOps.some(
    (o) => o.op === "format_runs" && (o.bold === false || o.italic === false),
  );
  return style !== undefined && dropped && HEADING_TAG.test(style);
}

/**
 * A line's operations once its hand-set formatting is cleared: a new style takes the paragraph's own properties
 * off too where `paragraph`, its runs' own properties are taken off, then the marks and faces the line shows are put
 * back, since clearing takes them too. A style set again unchanged would be the core's no_change, so a line that keeps
 * its style keeps its paragraph's own spacing.
 */
function clearOps(a: AnchorId, ops: readonly DocOp[], now: BlockLine, paragraph: boolean): DocOp[] {
  return [
    ...ops.map((o) => (o.op === "set_style" && paragraph ? { ...o, clear: true } : o)),
    { op: "format_runs", anchor: a, clear: true },
    ...restoredOps(a, now.meta, now.text),
  ];
}

/**
 * What a cleared line keeps of its text's operations: its links' looks, given or taken off, go on after the marks put
 * back (cut.ts), which stand for its other formats.
 */
function besideClear(op: DocOp): DocOp[] {
  if (op.op !== "format_runs") return [op];
  const { anchor, expect, occurrence, link } = op;
  if (link === undefined) return [];
  return [
    {
      op: "format_runs",
      anchor,
      ...(expect === undefined ? {} : { expect }),
      ...(occurrence === undefined ? {} : { occurrence }),
      link,
    },
  ];
}

/** A line's parts as the line to write gives them. */
interface Fix {
  meta: readonly string[];
  marker: BlockLine["marker"];
  label: string | null;
}

/**
 * The facts in [ ] and the computed label of a line, checked: what is refused, the line's parts to write, and the
 * number typed for its own.
 */
function partChecks(
  was: BlockLine,
  now: BlockLine,
  clears: boolean,
): { readonly refused: Refusal[]; readonly fix: Fix; readonly typed: string | null } {
  const refused: Refusal[] = [];
  const fix: Fix = { meta: now.meta, marker: now.marker, label: now.label };
  const kept = clears ? was.meta.filter((m) => m !== OTHER) : was.meta;
  if (factsOf(kept) !== factsOf(now.meta)) {
    refused.push(readOnly(factWords(was.meta, now.meta)));
    fix.meta = [
      ...(tagOf(now.meta) === null ? [] : [tagOf(now.meta) as string]),
      ...was.meta.filter((m) => FACTS.has(m)),
      ...now.meta.filter((m) => isFaceWord(m) || isParaLookWord(m) || spacingWord(m, {})),
    ];
  }
  const sameMarker = JSON.stringify(was.marker) === JSON.stringify(now.marker);
  // A label is the document's to compute: left out, it is read as kept; typed otherwise, as an item that moves reads
  // once saved, the save says which number the line got, where that is another (label_computed).
  const typed = sameMarker && now.label !== was.label ? now.label : null;
  if (typed !== null) fix.label = was.label;
  return { refused, fix, typed };
}

/** What a changed fact in [ ] says: what to write instead. */
function factWords(was: readonly string[], now: readonly string[]): string {
  const added = now.filter((m) => FACTS.has(m) && !was.includes(m));
  if (added.includes(OTHER))
    return "[other formatting] cannot be added: a save sets no hand-set font. Write the line without it.";
  if (was.includes("all hidden") && !now.includes("all hidden"))
    return "[all hidden] says the paragraph is hidden; keep it, or delete the line to delete the paragraph.";
  return `[${factsOf(was)}] is a fact of the document the folder shows; keep it as it was.`;
}
