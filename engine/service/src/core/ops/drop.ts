// delete_blocks on a block content control or a section break: a save that cut a long file to a handout kept the
// file's table of contents, which lives in a control, and two section breaks, since neither line could be deleted,
// and Word drew 26 error lines and a blank page. A control goes whole with its paragraphs; a section break's
// paragraph goes, so its section joins the next one, whose layout holds, as Word joins them.
import type { RefusalReason } from "@agentic-office/contracts";
import { editabilityOf } from "../projection/policy.ts";
import { present } from "../projection/present.ts";
import { unsafeShape } from "../revisions/read/refusal.ts";
import { endsContainer } from "../revisions/write/blocks.ts";
import { children, type WBlock, type WPara, type WSdtBlock } from "../wml/index.ts";
import { carried, nextSection, type Carry } from "./carry.ts";
import { contentProblem } from "./content.ts";
import { found, notEditable, refuse, type Context, type Found, type Target } from "./targets.ts";

/** A deletion's target as delete.ts plans it: a control's other paragraphs go with its first. */
export interface Dropped {
  readonly target: Target;
  readonly para: WPara;
  readonly text: string;
  readonly last: null;
  readonly more?: readonly WPara[];
  readonly carry?: Carry;
}

/** A carry into a section whose break the batch deletes too (`gone`, by its properties' token) goes on past it. */
export function rechained(c: Context, carry: Carry, gone: ReadonlySet<number>): Carry {
  const n = c.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return carry;
  let into = carry.into;
  while (into >= 0 && gone.has(into))
    into = nextSection(n, n.t.parent[n.t.parent[into] ?? -1] ?? -1);
  return into < 0 || into === carry.into ? carry : { ...carry, into, at: n.t.start[into + 1] ?? 0 };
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
  const carry = carried(n, para.sect, para.at);
  if (carry === "lost") return refuse({ code: "protected_part", anchor: t.anchor, part: "header" });
  const problem = textGoes ? null : contentProblem(c, t, para, true);
  if (problem !== null) return refuse(problem);
  return found({ target: t, para, text: "", last: null, ...(carry === null ? {} : { carry }) });
}

function opaque(t: Target): RefusalReason {
  return {
    code: "opaque_target",
    anchor: t.anchor,
    construct: t.block.body.k === "opaque" ? t.block.body.construct : "control.block",
  };
}
