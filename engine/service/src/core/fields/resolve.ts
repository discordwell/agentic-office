// set_field resolved: the field its key names, and at each place it stands what its kind and its place take: an inline
// control's words, an older field's, a control's paragraphs, or a box's tick. A change somebody else has pending inside
// it is refused, as every edit over one is; the author's own is written over. A field tied to data in the file takes that
// along, and every other field tied to it.
import type { OpenDocument, ReceiptNote, RefusalReason } from "@agentic-office/contracts";
import type { AnchorId, OpId, PartName, SetField } from "@agentic-office/types";
import type { BoxPiece } from "../constructs/check.ts";
import { listProblem, pendingIn, type FillItem } from "../constructs/fill.ts";
import { resolveOlder } from "../constructs/older.ts";
import { issue } from "../constructs/words.ts";
import { layoutOf } from "../ops/layout.ts";
import { found, ownBy, pendingChange, refuse, type Context, type Found, type Target } from "../ops/targets.ts";
import type { Named, Revision, WPara } from "../wml/index.ts";
import type { XmlSplice } from "../xml/index.ts";
import type { Plan, Planned } from "../ops/plan.ts";
import { formFields, heldFor, shownFrom, textIn, WRITTEN, type FieldSite, type FormField } from "./find.ts";

export type FieldItem = FillItem | { readonly k: "tick"; readonly target: Target; readonly n: Named; readonly box: BoxPiece; readonly checked: boolean };

/** One field given a value: the one asked for, or one tied to the same data. */
export interface FieldFilled {
  readonly field: FormField;
  readonly items: readonly FieldItem[];
}

export interface FieldPlan {
  readonly k: "field";
  readonly index: number;
  readonly op: OpId;
  readonly notes: readonly ReceiptNote[];
  /** The key of the field asked for, and each that takes words, that one first. */
  readonly asked: string;
  readonly filled: readonly FieldFilled[];
  /** The data they are tied to, and what it holds with the value; null where they are tied to none. */
  readonly tie: { readonly key: string; readonly held: string } | null;
  /** What that data takes; null where it holds the value already. */
  readonly data: { readonly part: PartName; readonly splices: readonly XmlSplice[] } | null;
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

/** A value as a field shows it, and the day a date's is. */
interface Given {
  readonly value: string | boolean;
  readonly day?: string | undefined;
}

function itemAt(c: Context, f: FormField, site: FieldSite, { value, day }: Given, path: string): Found<FieldItem> {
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
    const own = ownBy(c.stamp);
    const isNew = is.blocks.every((b) => b.k === "p" && b.mark !== null) && inside.every((r) => r.kind === "ins" && own(r));
    if (inside[0] !== undefined && !isNew) return refuse({ code: "overlaps_foreign_revision", anchor: target.anchor, revision: pendingChange(inside[0], "") });
    return found({ k: "block", target, n, slot: { ...at, where: "block", sdt: is }, blocks: value.split("\n").map((t) => ({ text: t.replaceAll("\t", "⇥") })), isNew: isNew && inside.length > 0 });
  }
  const own: WPara | null = para === null ? null : { ...para, at: is.props.content, pieces: is.children };
  const layout = own === null ? null : layoutOf(own, c.wdoc, (el) => n.name[el] === "w:t");
  if (para === null || layout === null) return refuse({ code: "core_fault", guard: "post_write_check", id: `field layout ${f.key}` });
  const inside = pendingIn(layout);
  const theirs = foreignIn(c, target, [...is.revs, ...inside.revs], inside.text);
  if (theirs !== null) return refuse(theirs);
  const full = f.kind !== "date" ? null : c.tracked === true && f.tie !== null ? keptDay(is.props.date?.full ?? null, f.tie.held) : text === "" ? "" : day === undefined ? null : `${day}T00:00:00Z`;
  const held = c.tracked !== true || f.stale === null || typeof f.value !== "string" || f.value === "" || is.revs.length + inside.revs.length > 0 ? undefined : f.value.replaceAll("\n", "↵").replaceAll("\t", "⇥");
  return found({ k: "inline", target, n, slot: { ...at, where: "inline", para, control: is }, layout, text, full, ...(held === undefined ? {} : { held }) });
}

/** Tracked, a tied date's control keeps the day it had, which a rejection gives the data back (decided.ts); null for no change. */
const keptDay = (full: string | null, held: string): string | null => (full === null && /^\d{4}-\d\d-\d\d(?:T|$)/u.test(held) ? (held.length === 10 ? `${held}T00:00:00Z` : held) : null);

/** The field an op names, by its name on the block whose line shows it. */
export function fieldNamed(doc: OpenDocument, { stories }: Context["bound"], { anchor, field, nth = 1 }: SetField): FormField | undefined {
  const on = ({ sites: [site] }: FormField): AnchorId | undefined => stories.find((s) => s.story.scope === site?.scope)?.anchors[site?.block ?? -1];
  return formFields(doc).filter((f) => f.raw === field && on(f) === anchor)[nth - 1];
}

export function resolveField(c: Context, op: SetField, index: number, id: OpId): Found<FieldPlan> {
  const path = `ops[${index}].value`;
  const f = fieldNamed(c.state.doc, c.bound, op);
  if (f === undefined) return refuse(issue(`ops[${index}].field`, `there is no field "${op.field}" on {${op.anchor}}`, "the name of a field of the block"));
  return fillField(c, f, op, index, id);
}

/** A field given a value, and with it the data it is tied to and every other field tied to that. */
export function fillField(c: Context, f: FormField, given: Given & { readonly anchor: AnchorId }, index: number, id: OpId): Found<FieldPlan> {
  const path = `ops[${index}].value`;
  const { value, day } = given;
  if (f.shut === "locked") return refuse({ code: "protected_part", anchor: given.anchor, part: "locked_control" });
  if (f.shut !== null || (f.kind === "tick") !== (typeof value === "boolean"))
    return refuse(issue(path, `the field "${f.key}" does not take this value`, f.kind === "tick" ? "true or false" : "words"));
  if (typeof value === "string" && value !== "" && f.kind === "choice" && !f.free && !f.choices.includes(value))
    return refuse(listProblem(value, f.title, f.choices, path));
  const held = f.tie === null ? null : heldFor(f, value, day);
  const tied = f.tie === null || held === null ? [] : formFields(c.state.doc).filter((x) => x !== f && x.tie?.key === f.tie?.key && WRITTEN.has(x.shut));
  const all = [{ field: f, given }, ...tied.map((field) => ({ field, given: givenBy(field, held ?? "") }))];
  const filled: FieldFilled[] = [];
  for (const { field, given: own } of all) {
    if (textIn(field) === own.value && (field.hint === null || own.value !== "")) continue;
    const items: FieldItem[] = [];
    for (const site of field.sites) {
      const item = itemAt(c, field, site, own, path);
      if (!item.ok) return item;
      items.push(item.value);
    }
    filled.push({ field, items });
  }
  const data = f.tie === null || held === null || held === f.tie.held ? null : { part: f.tie.part, splices: f.tie.splices(held) };
  if (filled.length === 0 && data === null) return refuse({ code: "no_change", index, why: "already_filled" });
  const anchorOf = (site: FieldSite): AnchorId | undefined => c.bound.stories.find((s) => s.story.scope === site.scope)?.anchors[site.block];
  const others = new Set(filled.flatMap((x) => (x.field === f ? [] : x.field.sites.flatMap((site) => anchorOf(site) ?? []))));
  const notes: ReceiptNote[] = f.tie === null ? [] : [{ note: "tied_followed", name: f.tie.name, anchors: [...others] }];
  return found({ k: "field", index, op: id, notes, asked: f.key, filled, tie: f.tie === null || held === null ? null : { key: f.tie.key, held }, data });
}

/**
 * A batch's plans with each field written once: of those that give fields of one place in the data a value, the first
 * writes that and what else is tied to it, and each of the others its own field. Two values for one place are refused.
 */
export function tiedOnce(plans: readonly Plan[]): Planned {
  const out: Plan[] = [...plans];
  const firsts = new Map<string, number>();
  for (const [k, p] of plans.entries()) {
    if (p.k !== "field" || p.tie === null) continue;
    const at = firsts.get(p.tie.key);
    const first = at === undefined ? undefined : out[at];
    if (at === undefined || first?.k !== "field") {
      firsts.set(p.tie.key, k);
      continue;
    }
    if (first.tie?.held !== p.tie.held)
      return { ok: false, index: p.index, reason: issue(`ops[${p.index}].value`, `another field tied to the same data is given "${first.tie?.held}"`, "one value for all that are tied to it") };
    const own = p.filled.filter((x) => x.field.key === p.asked);
    out[at] = { ...first, filled: first.filled.filter((x) => x.field.key !== p.asked) };
    out[k] = { ...p, filled: own, data: null, notes: [] };
  }
  return { ok: true, plans: out };
}

function givenBy(f: FormField, held: string): Given {
  const { value, day } = shownFrom(f, held);
  return { value, day: day ?? undefined };
}

/** The blocks whose line shows a field. */
export function anchorsOf(bound: Context["bound"], f: FormField | undefined): AnchorId[] {
  const at = (site: FieldSite): AnchorId | undefined => bound.stories.find((s) => s.story.scope === site.scope)?.anchors[site.block];
  return [...new Set((f?.sites ?? []).flatMap((site) => at(site) ?? []))];
}
