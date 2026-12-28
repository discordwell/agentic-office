// set_field resolved: the field its key names, and at each place it stands what its kind and its place take: an inline
// control's words, an older field's, a control's paragraphs, or a box's tick. A change somebody else has pending inside
// it is refused, as every edit over one is; the author's own is written over.
import type { ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, SetField } from "@agentic-office/types";
import type { BoxPiece } from "../constructs/check.ts";
import { listProblem, pendingIn, type FillItem } from "../constructs/fill.ts";
import { resolveOlder } from "../constructs/older.ts";
import { issue } from "../constructs/words.ts";
import { layoutOf } from "../ops/layout.ts";
import { found, ownBy, pendingChange, refuse, type Context, type Found, type Target } from "../ops/targets.ts";
import type { Named, Revision, WPara } from "../wml/index.ts";
import { formFields, type FieldSite, type FormField } from "./find.ts";

export type FieldItem = FillItem | { readonly k: "tick"; readonly target: Target; readonly n: Named; readonly box: BoxPiece; readonly checked: boolean };

export interface FieldPlan {
  readonly k: "field";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  readonly field: FormField;
  readonly items: readonly FieldItem[];
}

function targetOf(c: Context, site: FieldSite): Target | null {
  const story = c.bound.stories.find((s) => s.story.scope === site.scope);
  const [block, anchor] = [story?.story.blocks[site.block], story?.anchors[site.block]];
  return story === undefined || block === undefined || anchor === undefined ? null : { anchor, story, index: site.block, block };
}

/** A change pending inside the field that is not the author's own. */
function foreignIn(c: Context, t: Target, revs: readonly Revision[], text: string): RefusalReason | null {
  const own = ownBy(c.stamp);
  const r = revs.find((x) => !own(x));
  return r === undefined ? null : { code: "overlaps_foreign_revision", anchor: t.anchor, revision: pendingChange(r, text) };
}

function itemAt(c: Context, f: FormField, site: FieldSite, { value, day }: SetField, path: string): Found<FieldItem> {
  const target = targetOf(c, site);
  if (target === null) return refuse({ code: "core_fault", guard: "post_write_check", id: `field ${f.key}` });
  const { is, n, para } = site;
  if (typeof value === "boolean") return is.k === "sdt" ? refuse(issue(path, "the box holds more than its sign", "a check box")) : found({ k: "tick", target, n, box: is, checked: value });
  const text = value.replaceAll("\n", "↵").replaceAll("\t", "⇥");
  if (is.k === "field") return para === null ? refuse(issue(path, "the field is in no paragraph", "a field in one")) : resolveOlder(c, { target, n, para }, is, text, path, true);
  const at = { anchor: target.anchor, story: c.bound.stories.indexOf(target.story), block: site.block, by: "control", name: f.tag } as const;
  if (is.k === "sdt") {
    // Its paragraphs are taken out and new ones put in, which no second change of them can stand on.
    const inside = is.blocks.flatMap((b) => (b.k !== "p" ? [] : [...(b.mark === null ? [] : [b.mark]), ...b.pieces.flatMap((p) => ("revs" in p ? p.revs : []))]));
    if (inside[0] !== undefined) return refuse({ code: "overlaps_foreign_revision", anchor: target.anchor, revision: pendingChange(inside[0], "") });
  }
  if (is.k === "sdt") return found({ k: "block", target, n, slot: { ...at, where: "block", sdt: is }, blocks: value.split("\n").map((t) => ({ text: t.replaceAll("\t", "⇥") })) });
  const own: WPara | null = para === null ? null : { ...para, at: is.props.content, pieces: is.children };
  const layout = own === null ? null : layoutOf(own, c.wdoc, (el) => n.name[el] === "w:t");
  if (para === null || layout === null) return refuse({ code: "core_fault", guard: "post_write_check", id: `field layout ${f.key}` });
  const inside = pendingIn(layout);
  const theirs = foreignIn(c, target, [...is.revs, ...inside.revs], inside.text);
  if (theirs !== null) return refuse(theirs);
  const full = f.kind !== "date" ? null : text === "" ? "" : day === undefined ? null : `${day}T00:00:00Z`;
  return found({ k: "inline", target, n, slot: { ...at, where: "inline", para, control: is }, layout, text, full });
}

/** The field an op names, by its name on the block whose line shows it. */
export function fieldNamed({ view, stories }: Context["bound"], { anchor, field, nth = 1 }: SetField): FormField | undefined {
  const on = ({ sites: [site] }: FormField): AnchorId | undefined => stories.find((s) => s.story.scope === site?.scope)?.anchors[site?.block ?? -1];
  return formFields(view).filter((f) => f.raw === field && on(f) === anchor)[nth - 1];
}

export function resolveField(c: Context, op: SetField, index: number, id: OpId): Found<FieldPlan> {
  const path = `ops[${index}].value`;
  const f = fieldNamed(c.bound, op);
  if (f === undefined) return refuse(issue(`ops[${index}].field`, `there is no field "${op.field}" on {${op.anchor}}`, "the name of a field of the block"));
  if (f.shut === "locked") return refuse({ code: "protected_part", anchor: op.anchor, part: "locked_control" });
  if (f.shut !== null || (f.kind === "tick") !== (typeof op.value === "boolean"))
    return refuse(issue(path, `the field "${f.key}" does not take this value`, f.kind === "tick" ? "true or false" : "words"));
  if (typeof op.value === "string" && op.value !== "" && f.kind === "choice" && !f.free && !f.choices.includes(op.value))
    return refuse(listProblem(op.value, f.title, f.choices, path));
  if (f.value === op.value) return refuse({ code: "no_change", index, why: "already_filled" });
  const items: FieldItem[] = [];
  for (const site of f.sites) {
    const item = itemAt(c, f, site, op, path);
    if (!item.ok) return item;
    items.push(item.value);
  }
  return found({ k: "field", index, op: id, notes: [], field: f, items });
}

/** The blocks whose line shows a field. */
export function anchorsOf(bound: Context["bound"], f: FormField | undefined): AnchorId[] {
  const at = (site: FieldSite): AnchorId | undefined => bound.stories.find((s) => s.story.scope === site.scope)?.anchors[site.block];
  return [...new Set((f?.sites ?? []).flatMap((site) => at(site) ?? []))];
}
