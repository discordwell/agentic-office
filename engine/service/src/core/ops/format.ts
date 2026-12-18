// The format operations resolved against the draft the batch applies to (doc.format): a paragraph style the document
// defines or a built-in one it lacks, list membership joined from a list item or a new list, and run formatting on a
// span (format-runs.ts). Each refusal is typed and writes nothing; a block that already has what was asked is
// no_change.
import type { RefusalReason } from "@agentic-office/contracts";
import type { FormatOp, OpId, SetList, SetStyle } from "@agentic-office/types";
import {
  paragraphStyleName,
  findStyle,
  hasLevel,
  headingLevel,
  styleNumbering,
  type StyleSheet,
} from "../styles/index.ts";
import type { Definition } from "../styles/define.ts";
import { builtinShown, builtinStyle, builtinXml } from "../styles/builtins.ts";
import { levelsMade } from "../styles/levels.ts";
import { kindAt, newList, type ListKind } from "../styles/lists.ts";
import { outlineLevels, typedNumbers } from "../styles/typed-numbers.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import { readRevision } from "../revisions/read/shape.ts";
import { child, children, type Named, type Revision, type WPara } from "../wml/index.ts";
import { headLook, restyleTo, sheetWith, styleLines } from "./first-look.ts";
import { firstUse, withBuiltin } from "./first-use.ts";
import { levelShown, listBeside, listsShown, styleList } from "./list-beside.ts";
import { formatPlan, type FormatPlan } from "./format-plan.ts";
import { resolveParagraph } from "./format-paragraph.ts";
import { resolveRuns } from "./format-runs.ts";
import {
  locateTarget,
  ownBy,
  pendingChange,
  refuse,
  textParagraph,
  type Context,
  type Found,
  type Target,
} from "./targets.ts";

const issue = (index: number, field: string, problem: string, expected: string): RefusalReason => ({
  code: "invalid_input",
  issues: [{ path: `ops[${index}].${field}`, problem, expected, didYouMean: null }],
});
const already = (index: number): RefusalReason => ({
  code: "no_change",
  index,
  why: "already_formatted",
});

/** The story elements a target's paragraph is in. */
export function namedOf(c: Context, t: Target): Named | null {
  return c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named ?? null;
}

/**
 * Another author's pending change that a style or a list would rewrite, since a paragraph holds one: their paragraph
 * property change or numbering insertion. Their insertion or deletion of the mark stays as it is.
 */
function foreignMark(
  c: Context,
  t: Target,
  n: Named,
  p: WPara,
  properties: boolean,
): RefusalReason | null {
  const own = ownBy(c.stamp);
  const pPr = child(n, p.at, "w:pPr");
  const numPr = pPr < 0 ? -1 : child(n, pPr, "w:numPr");
  const numIns = numPr < 0 ? -1 : child(n, numPr, "w:ins");
  const revs = properties
    ? [p.markFormat, numIns < 0 ? null : readRevision(n, numIns, "format")]
    : [];
  const theirs = revs.find((r): r is Revision => r !== null && !own(r));
  return theirs === undefined
    ? null
    : { code: "overlaps_foreign_revision", anchor: t.anchor, revision: pendingChange(theirs, "") };
}

/** Direct paragraph properties that clear removes: all but w:pStyle, w:numPr, the mark's w:rPr and w:sectPr. */
function clearable(n: Named, p: WPara): boolean {
  const pPr = child(n, p.at, "w:pPr");
  const keep = new Set(["w:pStyle", "w:numPr", "w:rPr", "w:sectPr", "w:pPrChange"]);
  return pPr >= 0 && children(n, pPr).some((c) => !keep.has(n.name[c] ?? ""));
}

function resolveStyle(
  c: Context,
  op: SetStyle,
  index: number,
  t: Target,
  n: Named,
  p: WPara,
): Found<FormatPlan> {
  const sheet = c.wdoc.sheet;
  const found = findStyle(sheet, op.style, "paragraph");
  if (!found.ok) {
    const built = builtinStyle(sheet, op.style, "paragraph");
    if (built === null)
      return refuse({
        code: "style_not_found",
        style: op.style,
        type: "paragraph",
        latent: found.latent,
        candidates: found.candidates,
      });
    // A built-in style the document lacks is added untracked, as Word adds it, and applied tracked.
    const shown = builtinShown(sheet, built);
    const lines = styleLines(c, built.id, { anchor: t.anchor, p, n });
    const hand = headLook(c, built.id, lines);
    const first = firstUse(
      c.wdoc,
      built.id,
      shown,
      lines,
      withBuiltin(sheet, built, hand),
      hand?.apart === true,
    );
    return {
      ok: true,
      value: formatPlan(op, index, t, n, p, {
        paragraph: { style: built.id, ...(op.clear === true ? { clear: true } : {}) },
        declared: { what: "style", text: blockText(t), style: shown },
        notes: [
          { note: "definition_added", what: "style", name: shown },
          ...(first === null ? [] : [first]),
        ],
        defines: [{ k: "style", id: built.id, xml: builtinXml(sheet, built, hand) }],
      }),
    };
  }
  const id = found.style.id;
  const clear = op.clear === true && clearable(n, p);
  if ((p.styleId ?? sheet.defaultParagraph) === id && !clear) return refuse(already(index));
  const shown = paragraphStyleName(sheet, id);
  const lines = styleLines(c, id, { anchor: t.anchor, p, n });
  const hand = headLook(c, id, lines);
  const restyle = hand === null ? null : restyleTo(sheet, id, hand);
  const after = restyle === null ? sheet : sheetWith(sheet, id, restyle.run);
  const first = firstUse(c.wdoc, id, shown, lines, after, hand?.apart === true);
  return {
    ok: true,
    value: formatPlan(op, index, t, n, p, {
      paragraph: { style: id, ...(op.clear === true ? { clear: true } : {}) },
      declared: { what: "style", text: blockText(t), style: shown },
      ...(first === null ? {} : { notes: [first] }),
      ...(restyle === null ? {} : { defines: [restyle.define] }),
    }),
  };
}

interface ItemStyle {
  readonly id: string;
  readonly shown: string;
  readonly define?: Definition;
  /** List Paragraph, which our items carry contextual spacing beside. */
  readonly listParagraph?: true;
}

/**
 * The style a Normal paragraph takes as it becomes a list item, as Word's bullet and numbering buttons give it: List
 * Paragraph, with its definition when the document lacks it, and contextual spacing on the item itself, since a
 * document's own List Paragraph may lack it, and without it each item keeps Normal's space after. Another style
 * stays.
 */
function itemStyle(sheet: StyleSheet, p: WPara): ItemStyle | null {
  if ((p.styleId ?? sheet.defaultParagraph) !== sheet.defaultParagraph) return null;
  const found = findStyle(sheet, "List Paragraph", "paragraph");
  if (found.ok)
    return {
      id: found.style.id,
      shown: paragraphStyleName(sheet, found.style.id),
      listParagraph: true,
    };
  const built = builtinStyle(sheet, "List Paragraph", "paragraph");
  if (built === null) return null;
  const define: Definition = { k: "style", id: built.id, xml: builtinXml(sheet, built) };
  return { id: built.id, shown: builtinShown(sheet, built), define, listParagraph: true };
}

/**
 * The style a Normal paragraph takes as it joins the list of an item of style `like`: that item's, so it looks like
 * the items it joins (List Paragraph with its contextual spacing), unless that is the default or a heading's. Another
 * style stays.
 */
function joinStyle(sheet: StyleSheet, p: WPara, like: string | null): ItemStyle | null {
  const plain = sheet.defaultParagraph;
  if ((p.styleId ?? plain) !== plain || like === null || like === plain) return null;
  if (headingLevel(sheet, like, null) !== null) return null;
  const listParagraph = findStyle(sheet, "List Paragraph", "paragraph");
  return {
    id: like,
    shown: paragraphStyleName(sheet, like),
    ...(listParagraph.ok && listParagraph.style.id === like
      ? { listParagraph: true as const }
      : {}),
  };
}

/** The style most of the story's list items of `kind` have (any kind for null), by id; undefined with none. */
function itemsStyle(c: Context, t: Target, kind: ListKind | null): string | undefined {
  const { sheet, numbering } = c.wdoc;
  const count = new Map<string, number>();
  for (const b of t.story.story.blocks) {
    const list = b.body.k === "text" ? b.body.list : null;
    if (list === null || b.source.k !== "p") continue;
    if (kind !== null && kindAt(numbering, sheet, list.listId, list.level) !== kind) continue;
    const id = b.source.para.styleId ?? sheet.defaultParagraph ?? "";
    count.set(id, (count.get(id) ?? 0) + 1);
  }
  let best: [string, number] | undefined;
  for (const e of count) if (best === undefined || e[1] > best[1]) best = e;
  return best?.[0];
}

/**
 * The style a Normal paragraph takes as it starts a new list: the look of the document's own lists of its kind, so
 * the items it has keep theirs (no style where theirs have none); with none of its kind, the list style the file
 * defines for it (List Bullet, List Number); else none where the document's other items have none; else Word's
 * (itemStyle). Another style stays.
 */
function newItemStyle(c: Context, t: Target, p: WPara, kind: ListKind): ItemStyle | null {
  const sheet = c.wdoc.sheet;
  const plain = sheet.defaultParagraph ?? "";
  if ((p.styleId ?? plain) !== plain) return null;
  const own = itemsStyle(c, t, kind);
  const word = itemStyle(sheet, p);
  if (own === undefined) {
    const listed = findStyle(sheet, kind === "bullet" ? "List Bullet" : "List Number", "paragraph");
    if (listed.ok)
      return { id: listed.style.id, shown: paragraphStyleName(sheet, listed.style.id) };
    return itemsStyle(c, t, null) === plain ? null : word;
  }
  if (own === plain) return null;
  return own === word?.id ? word : { id: own, shown: paragraphStyleName(sheet, own) };
}

function resolveList(
  c: Context,
  op: SetList,
  index: number,
  t: Target,
  n: Named,
  p: WPara,
): Found<FormatPlan> {
  const body = t.block.body;
  const now = body.k === "text" ? body.list : null;
  const sheet = c.wdoc.sheet;
  if (op.remove === true) {
    if (now === null) return refuse(already(index));
    const pStyle = p.styleId ?? sheet.defaultParagraph;
    return {
      ok: true,
      value: formatPlan(op, index, t, n, p, {
        paragraph: { num: null, styleNumbers: styleNumbering(sheet, pStyle) !== null },
        declared: { what: "list", text: blockText(t), list: null },
      }),
    };
  }
  if (op.kind !== undefined) return resolveNewList(c, op, op.kind, index, t, n, p);
  if (op.numbers !== undefined)
    return refuse(issue(index, "numbers", "numbers with no kind", "kind number beside it"));
  if (op.outline !== undefined)
    return refuse(issue(index, "outline", "outline with no kind", "kind number beside it"));
  const like = locateTarget(c, op.like ?? op.anchor);
  if (!like.ok) return like;
  const of = like.value.block.body;
  const list = of.k === "text" ? of.list : null;
  if (list === null)
    return refuse(
      issue(
        index,
        "like",
        op.like === undefined
          ? "the block is in no list, and like and kind are missing"
          : `{${like.value.anchor}} is no list item`,
        'a list item whose list the block joins, or kind "bullet" or "number" for a new list',
      ),
    );
  const level = op.level ?? list.level;
  const made =
    op.form === undefined
      ? null
      : levelsMade(c.wdoc.numbering, sheet, list.listId, level, op.form, levelShown(c));
  if (made === null && !hasLevel(c.wdoc.numbering, sheet, list.listId, level))
    return refuse(
      issue(
        index,
        "level",
        `list ${list.listId} has no level ${level}`,
        "a level the list's definition has",
      ),
    );
  if (now !== null && now.listId === list.listId && now.level === level)
    return refuse(already(index));
  const source = like.value.block.source;
  const style = joinStyle(sheet, p, source.k === "p" ? source.para.styleId : null);
  return {
    ok: true,
    value: formatPlan(op, index, t, n, p, {
      paragraph: {
        num: { numId: list.listId, ilvl: level },
        ...(style === null ? {} : { style: style.id }),
        ...(style?.listParagraph === true ? { contextual: true as const } : {}),
      },
      declared: {
        what: "list",
        text: blockText(t),
        list: { listId: list.listId, level },
        ...(style === null ? {} : { style: style.shown }),
      },
      ...(made === null
        ? {}
        : {
            defines: [made],
            notes: [
              {
                note: "definition_added" as const,
                what: "list" as const,
                name: `level ${level + 1}, numbered as typed`,
              },
            ],
          }),
    }),
  };
}

/**
 * A new list of `kind`, as Word's Bullets and Numbering buttons make one: its definition written untracked
 * (styles/lists.ts), and the paragraph numbered as a join writes it, tracked.
 */
function resolveNewList(
  c: Context,
  op: SetList,
  kind: ListKind,
  index: number,
  t: Target,
  n: Named,
  p: WPara,
): Found<FormatPlan> {
  if (op.like !== undefined)
    return refuse(
      issue(index, "kind", "kind with like", "kind for a new list, or like to join a list"),
    );
  const body = t.block.body;
  const now = body.k === "text" ? body.list : null;
  const level = op.level ?? 0;
  const { numbering, sheet } = c.wdoc;
  const typed = op.numbers === undefined ? undefined : typedNumbers(op.numbers);
  if (typed === null || (typed !== undefined && kind !== "number"))
    return refuse(
      issue(
        index,
        "numbers",
        `"${op.numbers ?? ""}" with kind ${kind}`,
        'a numbered list\'s first number, as "a)", "(i)", "A." or "1)", with kind number',
      ),
    );
  const outline = op.outline === undefined ? undefined : outlineLevels(op.outline);
  if (outline === null || (outline !== undefined && (kind !== "number" || typed !== undefined)))
    return refuse(
      issue(
        index,
        "outline",
        `${JSON.stringify(op.outline)} with kind ${kind}`,
        'the first number typed at each level, as ["C1", "C1.1"] or ["1.", "1.1"], with kind number and no numbers',
      ),
    );
  // An item already in a list of the kind starts a new one only in a form typed for it, a) where it read 1.
  const kept = typed === undefined && outline === undefined && now !== null && now.level === level;
  if (kept && kindAt(numbering, sheet, now.listId, level) === kind) return refuse(already(index));
  // A multi-level list's items take List Paragraph, as Word's multi-level list button gives them; List Number holds a
  // list of its own.
  const style = outline === undefined ? newItemStyle(c, t, p, kind) : itemStyle(sheet, p);
  const list = newList(
    numbering,
    listsShown(c),
    kind,
    level,
    typed,
    (typed === undefined ? null : listBeside(c, t, level)) ??
      styleList(c, style?.id ?? null, kind, level),
    outline,
  );
  const added = style?.define === undefined ? [] : [style.define];
  return {
    ok: true,
    value: formatPlan(op, index, t, n, p, {
      paragraph: {
        num: { numId: list.numId, ilvl: level },
        ...(style === null ? {} : { style: style.id }),
        ...(style?.listParagraph === true ? { contextual: true as const } : {}),
      },
      declared: {
        what: "list",
        text: blockText(t),
        list: { listId: list.numId, level },
        ...(style === null ? {} : { style: style.shown }),
      },
      notes: [
        {
          note: "definition_added",
          what: "list",
          name: kind === "bullet" ? "Bullets" : "Numbering",
        },
        ...(style === null || added.length === 0
          ? []
          : [{ note: "definition_added" as const, what: "style" as const, name: style.shown }]),
      ],
      defines: [list, ...added],
    }),
  };
}

function blockText(t: Target): string {
  return t.block.body.k === "text" ? t.block.body.text : "";
}

export function resolveFormat(
  c: Context,
  op: FormatOp,
  index: number,
  id: OpId,
): Found<FormatPlan> {
  const located = locateTarget(c, op.anchor);
  if (!located.ok) return located;
  const t = located.value;
  const para = textParagraph(c, t);
  if (!para.ok) return para;
  const shape = unsafeShape(c.state, t.anchor);
  if (shape !== null) return refuse(shape);
  const n = namedOf(c, t);
  if (n === null)
    return refuse({ code: "core_fault", guard: "post_write_check", id: `story of ${t.anchor}` });
  const props = op.op !== "format_runs" && !(op.op === "set_paragraph" && op.toStyle === true);
  const mark = foreignMark(c, t, n, para.value, props);
  if (mark !== null) return refuse(mark);
  const r =
    op.op === "set_style"
      ? resolveStyle(c, op, index, t, n, para.value)
      : op.op === "set_list"
        ? resolveList(c, op, index, t, n, para.value)
        : op.op === "set_paragraph"
          ? resolveParagraph(c, op, index, t, n, para.value)
          : resolveRuns(c, op, index, t, n, para.value);
  return r.ok ? { ok: true, value: { ...r.value, op: id } } : r;
}
