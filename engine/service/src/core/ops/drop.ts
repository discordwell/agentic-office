// delete_blocks on a block content control or a section break: a save that cut a long file to a handout kept the
// file's table of contents, which lives in a control, and two section breaks, since neither line could be deleted,
// and Word drew 26 error lines and a blank page. A control goes whole with its paragraphs; a section break's
// paragraph goes, so its section joins the next one, whose layout holds, as Word joins them.
import type { RefusalReason } from "@agentic-office/contracts";
import { editabilityOf } from "../projection/policy.ts";
import type { ViewBlock } from "../projection/model.ts";
import { present } from "../projection/present.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import { endsContainer } from "../revisions/write/blocks.ts";
import { children, sectionProps, type WBlock, type WPara, type WSdtBlock } from "../wml/index.ts";
import { carried, droppedOf, type Carry, type Joining } from "./carry.ts";
import { contentProblem } from "./content.ts";
import { goneWith, type GoneBlock } from "./stories-gone.ts";
import { found, notEditable, refuse, type Context, type Found, type Target } from "./targets.ts";

/** A deletion's target as delete.ts plans it: a control's other paragraphs go with its first. */
export interface Dropped {
  readonly target: Target;
  readonly para: WPara;
  readonly text: string;
  readonly last: null;
  readonly more?: readonly WPara[];
  readonly carry?: Carry;
  readonly stories?: readonly GoneBlock[];
}

/** The refusal for a block whose story the policy closes, or null when it is open. */
function closed(c: Context, t: Target): RefusalReason | null {
  if (editabilityOf(t.story.story.editable, t.block.scope, c.parts).edit) return null;
  return (
    notEditable(c, t) ?? { code: "protected_part", anchor: t.anchor, part: "restricted_editing" }
  );
}

/** A control's paragraphs, a nested control's too; null when it holds a table, which goes another way. */
function paragraphsOf(blocks: readonly WBlock[]): WPara[] | null {
  const out: WPara[] = [];
  for (const b of blocks) {
    if (b.k === "tbl") return null;
    const inner = b.k === "p" ? [b] : paragraphsOf(b.blocks);
    if (inner === null) return null;
    out.push(...inner);
  }
  return out;
}

/** The last block of its container: deleting it would leave the cell or the body with no paragraph. */
function endsItsContainer(c: Context, t: Target, at: number): boolean {
  const n = c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named;
  if (n === undefined) return true;
  return !children(n, n.t.parent[at] ?? -1).some(
    (x) => x > at && (n.name[x] === "w:p" || n.name[x] === "w:tbl" || n.name[x] === "w:sdt"),
  );
}

/** The block content control the line is: one shown whole, or one round this paragraph alone (wml/held.ts). */
export function controlOf(t: Target): WSdtBlock | undefined {
  const s = t.block.source;
  return s.k === "sdt" ? s.sdt : s.k === "p" ? s.para.held : undefined;
}

/** A block content control's line deleted: every paragraph in it, and the control with them. */
export function resolveControl(c: Context, t: Target): Found<Dropped> {
  const sdt = controlOf(t);
  if (sdt === undefined) return refuse(notEditable(c, t) ?? opaque(t));
  const stop = closed(c, t);
  if (stop !== null) return refuse(stop);
  const paras = paragraphsOf(sdt.blocks);
  const [first, ...more] = paras ?? [];
  if (sdt.props.lock === "sdt" || sdt.props.lock === "both" || first === undefined)
    return refuse(opaque(t));
  if (endsItsContainer(c, t, sdt.at)) return refuse(opaque(t));
  const shape = unsafeShape(c.state, t.anchor);
  if (shape !== null) return refuse(shape);
  for (const p of [first, ...more]) {
    const problem = contentProblem(c, t, p);
    if (problem !== null) return refuse(problem);
  }
  return found({ target: t, para: first, text: "", last: null, more });
}

/** What the batch leaves of the sections it joins: the breaks it deletes, and which sections still hold something. */
function joiningOf(c: Context, t: Target): Joining {
  const { story, anchors } = t.story;
  const batch = c.batch ?? [];
  const deleted = new Set(
    batch.flatMap((op) => (op.op === "delete_blocks" ? op.targets.map((x) => anchors.indexOf(x.anchor)) : [])),
  );
  const paths = story.blocks.flatMap((b, i) => (deleted.has(i) ? [b.path] : []));
  const within = (b: ViewBlock): boolean => paths.some((p) => p.every((v, k) => b.path[k] === v));
  // Where the batch puts new words: before the block at this index.
  const written = batch.flatMap((op) => {
    if (op.op !== "insert_blocks" && op.op !== "replace_text") return [];
    const i = anchors.indexOf(op.anchor);
    return i < 0 ? [] : [op.op === "insert_blocks" && op.where === "after" ? i + 1 : i];
  });
  const at = (sect: number): number =>
    story.blocks.findIndex((b) => b.source.k === "sect" && b.source.para.sect === sect);
  return {
    gone: (sect) => deleted.has(at(sect)),
    holds: (sect) => {
      const end = at(sect);
      if (end < 0) return true;
      const from = story.blocks.slice(0, end).findLastIndex((b) => b.source.k === "sect") + 1;
      const stays = story.blocks.slice(from, end).some((b) => !within(b) && !blank(b));
      return stays || written.some((i) => i >= from && i <= end);
    },
  };
}

/** An empty paragraph with no change waiting in it. */
const blank = (b: ViewBlock): boolean =>
  b.source.k === "p" && b.body.k === "text" && b.body.text.trim() === "" && b.body.pending.length === 0;

/**
 * A section break's line deleted: its paragraph goes, mark and all. One that holds words goes only with its text's
 * line (`textGoes`), which deletes the same paragraph.
 */
export function resolveBreak(c: Context, t: Target, textGoes: boolean): Found<Dropped> {
  if (t.block.source.k !== "sect") return refuse(opaque(t));
  const stop = closed(c, t);
  if (stop !== null) return refuse(stop);
  const para = t.block.source.para;
  const pres = present(para.pieces, c.wdoc);
  if ((pres.content && !textGoes) || pres.units.length > 0)
    return refuse({ code: "protected_part", anchor: t.anchor, part: "section_properties" });
  const n = c.wdoc.stories.find((s) => s.part === t.story.story.part)?.named;
  if (n === undefined || endsContainer(n, para.at))
    return refuse({ code: "protected_part", anchor: t.anchor, part: "section_properties" });
  const joining = joiningOf(c, t);
  const carry = carried(n, para.sect, joining);
  if (carry !== null && "lost" in carry)
    return refuse({ code: "protected_part", anchor: t.anchor, part: carry.lost });
  const problem = textGoes ? null : contentProblem(c, t, para, true);
  if (problem !== null) return refuse(problem);
  // A part two of the batch's breaks name goes with both, so the references of each count.
  const drop = sectionProps(n).flatMap((s) => (joining.gone(s) ? droppedOf(n, s, joining) : []));
  const own = droppedOf(n, para.sect, joining);
  const stories = goneWith(c, { n, part: t.story.story.part }, drop, own);
  return found({ target: t, para, text: "", last: null, stories, ...(carry === null ? {} : { carry }) });
}

function opaque(t: Target): RefusalReason {
  return {
    code: "opaque_target",
    anchor: t.anchor,
    construct: t.block.body.k === "opaque" ? t.block.body.construct : "control.block",
  };
}
