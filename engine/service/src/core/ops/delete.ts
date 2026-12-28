// delete_blocks resolved: each target is a whole paragraph the model named by its first words, whose deletion takes
// nothing with it that the model cannot see or may not remove.
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import { closestMiss, foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId, DeleteBlocks, OpId, ReplaceText } from "@agentic-office/types";
import { anchorFate } from "../anchors/fate.ts";
import type { ViewBlock } from "../projection/model.ts";
import { present } from "../projection/present.ts";
import { occurrences } from "../projection/span.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import { movesMarked } from "../revisions/write/index.ts";
import { styleNumbering } from "../styles/index.ts";
import { child, children, type Named, type WPara } from "../wml/index.ts";
import { contentProblem } from "./content.ts";
import type { Carry } from "./carry.ts";
import { controlOf, resolveBreak, resolveControl } from "./drop.ts";
import type { GoneBlock } from "./stories-gone.ts";
import { formatPlan, type FormatPlan } from "./format-plan.ts";
import { resolveReplace, type ReplacePlan } from "./replace.ts";
import { resolveTableDrop, type TableDrop } from "./table-delete.ts";
import {
  blockText,
  elsewhere,
  found,
  locateTarget,
  noteMark,
  notEditable,
  refuse,
  textParagraph,
  type Context,
  type Found,
  type Target,
} from "./targets.ts";

export interface DeleteTarget {
  readonly target: Target;
  readonly para: WPara;
  readonly text: string;
  /** The paragraph ends its container. The batch may give it a successor (plan.ts), or it is emptied. */
  readonly last: LastParagraph | null;
  /** The paragraph stands right above a table, with nothing but paragraphs up to another one (betweenOf). */
  readonly between?: BetweenTables;
  /** The paragraph holds a section's break that stays: its words go alone. */
  readonly keeps?: LastParagraph;
  /** A block content control's other paragraphs, which go with it (drop.ts). */
  readonly more?: readonly WPara[];
  /** A deleted section break's header and footer references, for the next section (drop.ts). */
  readonly carry?: Carry;
  /** The headers' and footers' blocks no section shows once this break is gone (stories-gone.ts). */
  readonly stories?: readonly GoneBlock[];
  /** Direct, a container's last paragraph that goes whole, not emptied (goesWhole). */
  readonly whole?: true;
}
export interface LastParagraph {
  /** The edit that empties it, null when it is already empty, or that edit's refusal. */
  readonly empty: Found<ReplacePlan | null>;
  /** A list item's list taken off it as it is emptied, which would leave its bullet or number alone; else null. */
  readonly unlisted: FormatPlan | null;
  /** What deleting it with a successor would refuse: the note's own mark, which emptying keeps. */
  readonly kept: RefusalReason | null;
}
/** The paragraphs between two tables, which Word joins into one table where they touch, by their tokens. */
export interface BetweenTables {
  readonly run: readonly number[];
  readonly tables: readonly [number, number];
  readonly empty: LastParagraph;
}
export interface DeletePlan {
  readonly k: "delete";
  readonly index: number;
  readonly op: OpId;
  readonly targets: readonly DeleteTarget[];
  /** Tables, rows and columns (by a cell's anchor) the op deletes (table-delete.ts). */
  readonly tables?: readonly TableDrop[];
  /** The space empty paragraphs gave, which goes with them. */
  readonly notes?: readonly ReceiptNote[];
}

function startsWith(text: string, expect: string): boolean {
  const want = foldMap(expect.trim()).folded;
  const have = foldMap(text.trimStart()).folded;
  return want === "" ? have.trim() === "" : have.startsWith(want);
}

function lastOf(
  c: Context,
  t: Target,
  para: WPara,
  op: { readonly index: number; readonly id: OpId },
  kept: RefusalReason | null,
): LastParagraph | null {
  const n = c.wdoc.stories.find((s) => s.scope === t.block.scope)?.named;
  if (n === undefined) return null;
  const parent = n.t.parent[para.at] ?? -1;
  const after = children(n, parent).filter((x) => x > para.at && n.name[x] === "w:p");
  return after.length > 0 ? null : emptying(c, t, para, op, kept, n, { note: "paragraph_emptied", anchor: t.anchor });
}

/** The paragraphs above a table, `para` the last, up to another table; undefined where something else stands there. */
function betweenOf(
  c: Context,
  t: Target,
  para: WPara,
  op: { readonly index: number; readonly id: OpId },
): BetweenTables | undefined {
  const n = c.wdoc.stories.find((s) => s.scope === t.block.scope)?.named;
  if (n === undefined) return undefined;
  const beside = children(n, n.t.parent[para.at] ?? -1).filter((x) => BLOCKS.has(n.name[x] ?? ""));
  const at = beside.indexOf(para.at);
  const above = beside.findLastIndex((x, k) => k < at && n.name[x] !== "w:p");
  const tables = [beside[above] ?? -1, beside[at + 1] ?? -1] as const;
  if (tables.some((x) => n.name[x] !== "w:tbl")) return undefined;
  return { run: beside.slice(above + 1, at + 1), tables, empty: emptying(c, t, para, op, null, n, { note: "paragraph_emptied", anchor: t.anchor, between: true }) };
}

/** The edits that leave a paragraph without its words, where one must stand. */
function emptying(
  c: Context,
  t: Target,
  para: WPara,
  op: { readonly index: number; readonly id: OpId },
  kept: RefusalReason | null,
  n: Named,
  said: ReceiptNote | null,
): LastParagraph {
  const text = blockText(t.block);
  const mark = noteMark(para);
  const shown = mark === undefined ? "" : present([mark], c.wdoc).text;
  const from = text.startsWith(shown) ? shown.length : 0;
  const rest = text.slice(from);
  const emptied = said === null ? [] : [said];
  const unlisted = unlistedOf(c, t, para, op, n, text.slice(0, from));
  if (rest === "") {
    const alone = unlisted === null ? null : { ...unlisted, notes: emptied };
    return { empty: found(null), unlisted: alone, kept };
  }
  const hits = occurrences(text, rest);
  const edit: ReplaceText = {
    op: "replace_text",
    anchor: t.anchor,
    expect: rest,
    replace: "",
    exact: true,
    ...(hits.length > 1 ? { occurrence: hits.indexOf(from) + 1 } : {}),
  };
  const r = resolveReplace(c, edit, op.index, op.id, []);
  return {
    empty: r.ok ? found({ ...r.value, notes: [...r.value.notes, ...emptied] }) : r,
    unlisted,
    kept,
  };
}

/** The format that takes paragraph `para` of `t`, left with the words `left`, out of its list; null for no item. */
function unlistedOf(
  c: Context,
  t: Target,
  para: WPara,
  op: { readonly index: number; readonly id: OpId },
  n: Named,
  left: string,
): FormatPlan | null {
  if (t.block.body.k !== "text" || t.block.body.list === null) return null;
  const sheet = c.wdoc.sheet;
  const numbers = styleNumbering(sheet, para.styleId ?? sheet.defaultParagraph) !== null;
  const plan = formatPlan({ op: "set_list", anchor: t.anchor, remove: true }, op.index, t, n, para, {
    paragraph: { num: null, styleNumbers: numbers },
    declared: { what: "list", text: left, list: null },
  });
  return { ...plan, op: op.id };
}

/** The markers of bookmarks and comments, which go along with a paragraph the batch puts in again elsewhere. */
const MARKERS = new Set([
  "w:bookmarkStart",
  "w:bookmarkEnd",
  "w:commentRangeStart",
  "w:commentRangeEnd",
  "w:commentReference",
]);
/** What a paragraph that goes whole may not hold: a marker whose pair, or a mark whose part, may stand elsewhere. */
const PAIRED = new Set([
  ...MARKERS,
  "w:fldChar",
  "w:footnoteReference",
  "w:endnoteReference",
  "w:footnoteRef",
  "w:endnoteRef",
  "w:sectPr",
]);

/**
 * Direct, the paragraphs a batch deletes at a container's end go whole, not the last emptied, when the paragraph just
 * before them stays and holds no section break: the container still holds a paragraph, and no empty one is left behind
 * (and a report's emptied last item kept its bullet). The run's tokens, from the container's last paragraph `t` back;
 * null for none. One of the `moved` takes its markers along (plan-gaps.ts), where none of them reaches past it.
 */
function wholeRun(
  c: Context,
  t: DeleteTarget,
  gone: (at: number) => boolean,
  moved: (at: number) => boolean,
): number[] | null {
  const n = c.wdoc.stories.find((s) => s.scope === t.target.block.scope)?.named;
  if (n === undefined || t.last === null || t.last.kept !== null) return null;
  const holds = (p: number): boolean => {
    const along = moved(p) && movesMarked(n, p);
    for (let i = p; i <= (n.t.pair[p] ?? p); i++) {
      const name = n.name[i] ?? "";
      if (PAIRED.has(name) && !(along && MARKERS.has(name))) return true;
    }
    return false;
  };
  const siblings = children(n, n.t.parent[t.para.at] ?? -1).filter((x) => x <= t.para.at);
  const run: number[] = [];
  let k = siblings.length - 1;
  for (let p = siblings[k]; p !== undefined && n.name[p] === "w:p" && gone(p); p = siblings[--k]) {
    if (holds(p)) return null;
    run.push(p);
  }
  const before = siblings[k];
  if (before === undefined || n.name[before] !== "w:p") return null;
  const pPr = child(n, before, "w:pPr");
  return pPr < 0 || child(n, pPr, "w:sectPr") < 0 ? run : null;
}

/**
 * Which of a batch's deleted paragraphs go whole (wholeRun): none when its changes are tracked, or where the policy
 * gives no dropBlocks (ao's session alone does, as for a control's or a break's line, drop.ts).
 */
export function wholeOf(
  c: Context,
  ctx: { readonly mode: "tracked" | "direct" },
  deletes: readonly DeletePlan[],
): (t: DeleteTarget) => boolean {
  const at = (t: DeleteTarget, p: number): string => `${t.target.story.story.part}|${p}`;
  const targets = deletes.flatMap((d) => d.targets);
  const gone = new Set(targets.map((t) => at(t, t.para.at)));
  const again = movedTo(c);
  const once = (a: AnchorId): boolean => again.filter((x) => x === a).length === 1;
  const moved = new Set(
    targets.flatMap((t) => (once(t.target.anchor) ? [at(t, t.para.at)] : [])),
  );
  const whole = new Set<string>();
  if (ctx.mode === "direct" && c.drops === true)
    for (const t of targets)
      for (const p of wholeRun(
        c,
        t,
        (x) => gone.has(at(t, x)),
        (x) => moved.has(at(t, x)),
      ) ?? [])
        whole.add(at(t, p));
  return (t) => whole.has(at(t, t.para.at));
}

/** Deleting a note's last paragraph would take only its own mark, which emptying it keeps. */
function markOnly(c: Context, para: WPara, problem: RefusalReason | null): RefusalReason | null {
  const mark = noteMark(para);
  if (problem?.code !== "would_drop_atom" || mark === undefined) return null;
  return problem.atoms.length === 1 && problem.atoms[0] === present([mark], c.wdoc).text
    ? problem
    : null;
}

const TABLE_KINDS = new Set(["table", "row", "cell"]);
const BLOCKS = new Set(["w:p", "w:tbl", "w:sdt"]);

/** The paragraphs whose section break's line, and whose text's line, the operation deletes. */
interface Breaks {
  readonly marks: ReadonlySet<number>;
  readonly texts: ReadonlySet<number>;
}

function breaksOf(c: Context, op: DeleteBlocks): Breaks {
  const marks = new Set<number>();
  const texts = new Set<number>();
  for (const x of c.drops === true ? op.targets : []) {
    const l = locateTarget(c, x.anchor);
    const s = l.ok ? l.value.block.source : null;
    if (s?.k === "sect") marks.add(s.para.at);
    else if (s?.k === "p") texts.add(s.para.at);
  }
  return { marks, texts };
}

function resolveTarget(
  c: Context,
  anchor: AnchorId,
  expect: string,
  index: number,
  id: OpId,
  breaks: Breaks,
): Found<DeleteTarget | TableDrop> {
  const located = locateTarget(c, anchor);
  if (!located.ok) {
    const fate = anchorFate(anchor, c.state.anchors, new Map());
    return fate.fate === "deleted"
      ? refuse({ code: "no_change", index, why: "already_deleted" })
      : located;
  }
  const t = located.value;
  if (c.drops === true && t.block.source.k === "sect")
    return resolveBreak(c, t, breaks.texts.has(t.block.source.para.at));
  if (c.drops === true && controlOf(t) !== undefined) return resolveControl(c, t);
  if (TABLE_KINDS.has(t.block.kind)) {
    const stop = notEditable(c, t);
    if (stop !== null && stop.code !== "invalid_input") return refuse(stop);
    return resolveTableDrop(c, t, expect, index);
  }
  const para = textParagraph(c, t);
  if (!para.ok) return para;
  const text = blockText(t.block);
  if (!startsWith(text, expect))
    return refuse({
      code: "expected_text_mismatch",
      anchor,
      expect,
      blockText: text,
      closest: closestMiss(text, expect),
      elsewhere: elsewhere(t, expect),
    });
  const shape = unsafeShape(c.state, anchor);
  if (shape !== null) return refuse(shape);
  const own = para.value.sect >= 0 && !breaks.marks.has(para.value.at) && c.drops === true;
  const problem = contentProblem(c, t, para.value, own || breaks.marks.has(para.value.at));
  const kept = markOnly(c, para.value, problem);
  if (problem !== null && kept === null) return refuse(problem);
  const named = c.wdoc.stories.find((s) => s.scope === t.block.scope)?.named;
  if (own && kept === null && named !== undefined)
    return found({ target: t, para: para.value, text, last: null, keeps: emptying(c, t, para.value, { index, id }, null, named, null) });
  const last = lastOf(c, t, para.value, { index, id }, kept);
  if (last === null && kept !== null) return refuse(kept);
  const between = betweenOf(c, t, para.value, { index, id });
  return found({ target: t, para: para.value, text, last, ...(between === undefined ? {} : { between }) });
}

export function resolveDelete(
  c: Context,
  op: DeleteBlocks,
  index: number,
  id: OpId,
): Found<DeletePlan> {
  if (op.targets.length === 0)
    return refuse({
      code: "invalid_input",
      issues: [
        {
          path: `ops[${index}].targets`,
          problem: "empty",
          expected: "at least one target",
          didYouMean: null,
        },
      ],
    });
  const targets: DeleteTarget[] = [];
  const tables: TableDrop[] = [];
  const breaks = breaksOf(c, op);
  for (const x of op.targets) {
    const r = resolveTarget(c, x.anchor, x.expect, index, id, breaks);
    if (!r.ok) return r;
    if ("para" in r.value) targets.push(r.value);
    else tables.push(r.value);
  }
  const notes = spacerNote(targets, new Set(movedTo(c)));
  return found({
    k: "delete",
    index,
    op: id,
    targets,
    tables,
    ...(notes === null ? {} : { notes: [notes] }),
  });
}

/** The paragraphs the batch puts in again at another place (NewBlock.moved), each as often as it does. */
const movedTo = (c: Context): AnchorId[] =>
  (c.batch ?? []).flatMap((op) =>
    op.op === "insert_blocks"
      ? op.blocks.flatMap((b) => (b.moved === true && b.like !== undefined ? [b.like] : []))
      : [],
  );

/** A paragraph with words. */
const worded = (b: ViewBlock): boolean =>
  b.kind === "paragraph" && b.body.k === "text" && b.body.text.trim() !== "";

/**
 * The note on empty paragraphs a delete takes from between a story's paragraphs with words: it names a paragraph
 * with words before the first, whose style can take the space. One with no words after it spaced nothing, and one the
 * batch puts in again elsewhere (`moved`) did not go.
 */
function spacerNote(
  targets: readonly DeleteTarget[],
  moved: ReadonlySet<AnchorId>,
): ReceiptNote | null {
  const spacers = targets.filter(
    (x) =>
      !moved.has(x.target.anchor) &&
      x.text.trim() === "" &&
      x.target.block.kind === "paragraph" &&
      x.target.story.story.blocks.slice(x.target.index + 1).some(worded),
  );
  const first = spacers[0];
  if (first === undefined) return null;
  const blocks = first.target.story.story.blocks;
  const at = blocks
    .slice(0, first.target.index)
    .findLastIndex(worded);
  const anchor = first.target.story.anchors[at];
  return anchor === undefined ? null : { note: "spacers_removed", count: spacers.length, anchor };
}
