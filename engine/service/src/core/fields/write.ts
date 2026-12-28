// A FieldPlan written: each place of the field by the writer of its kind (constructs/write-fill.ts, write-older.ts,
// write-check.ts), and what each block that shows one then reads, worked out from its pieces with the new values in them.
import type { AnchorId, OpId, PartName } from "@agentic-office/types";
import type { ConstructState } from "../constructs/host.ts";
import type { ConstructPlan } from "../constructs/resolve.ts";
import { tickSplices } from "../constructs/write-check.ts";
import { inlineSplices, ownLook, valueProps, writeBlock } from "../constructs/write-fill.ts";
import { olderWords, olderWritten } from "../constructs/write-older.ts";
import { ownBy, type Target } from "../ops/targets.ts";
import { boxWords, isTextBox, shownText } from "../projection/box-words.ts";
import { atomToken, quote } from "../projection/coverage.ts";
import { present } from "../projection/present.ts";
import { wordsAlone } from "@agentic-office/contracts/marks";
import type { ParagraphLike } from "../revisions/write/blocks.ts";
import { newRun, wAt, type W } from "../revisions/write/xml.ts";
import { holdsLine } from "../wml/held.ts";
import { child, children, type ControlProps, type Named, type Piece, type Revision, type WBlock } from "../wml/index.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import { hintOf, type Hint } from "./hint.ts";
import type { FieldItem, FieldPlan } from "./resolve.ts";

/** What the control or older field at a token shows once written. */
type Values = ReadonlyMap<number, string | boolean>;

const LEAF = { run: -1, el: -1, revs: [], props: {}, direct: {}, rStyle: null, format: null } as const;
/** Words as pieces, a line's end and a tab each one of its own. */
const leaves = (text: string): Piece[] =>
  text.split(/([↵⇥])/u).flatMap((x): Piece[] => (x === "" ? [] : x === "↵" ? [{ ...LEAF, k: "break" }] : x === "⇥" ? [{ ...LEAF, k: "tab" }] : [{ ...LEAF, k: "text", text: x }]));

function piecesWith(pieces: readonly Piece[], now: Values): Piece[] {
  return pieces.map((p): Piece => {
    if (p.k === "object") return { ...p, inner: blocksWith(p.inner, now) };
    if (p.k !== "control" && p.k !== "field" && p.k !== "link") return p;
    const value = p.k === "link" ? undefined : now.get(p.at);
    if (p.k === "link") return { ...p, children: piecesWith(p.children, now) };
    if (p.k === "control") {
      if (value === undefined) return { ...p, children: piecesWith(p.children, now) };
      const { box } = p.props;
      if (typeof value === "boolean") return box === null ? p : { ...p, props: { ...p.props, box: { ...box, checked: value } } };
      return { ...p, children: leaves(value) };
    }
    if (value === undefined) return { ...p, result: piecesWith(p.result, now) };
    if (typeof value === "boolean") return { ...p, box: value };
    if (p.form?.k === "list") return { ...p, form: { ...p.form, chosen: p.form.entries.indexOf(value) } };
    return { ...p, result: leaves(value) };
  });
}
function blocksWith(blocks: readonly WBlock[], now: Values): WBlock[] {
  return blocks.map((b): WBlock => {
    if (b.k === "p") return { ...b, pieces: piecesWith(b.pieces, now) };
    const lines = b.k === "sdt" ? now.get(b.at) : undefined;
    const like = b.k === "sdt" ? b.blocks.find((x) => x.k === "p") : undefined;
    if (b.k === "sdt" && typeof lines === "string" && like !== undefined)
      return { ...b, blocks: lines.split("\n").map((t) => ({ ...like, mark: null, pieces: leaves(t) })) };
    if (b.k === "sdt") return { ...b, blocks: blocksWith(b.blocks, now) };
    return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: blocksWith(c.blocks, now) })) })) };
  });
}

/** What stands in a control's properties before w:showingPlcHdr (CT_SdtPr, ECMA-376 17.5.2.38). */
const BEFORE_FLAG = ["w:rPr", "w:alias", "w:tag", "w:id", "w:lock", "w:placeholder", "w:temporary"];

/** The flag that the words of a control are its hint and none of a person's. */
export function hintFlag(n: Named, props: ControlProps, w: W): XmlSplice {
  const last = Math.max(...BEFORE_FLAG.map((name) => child(n, props.pr, name)));
  const at = last < 0 ? (n.t.start[props.pr + 1] ?? 0) : elementRange(n.t, last).to;
  return { from: at, to: at, text: `<${w.el("showingPlcHdr")}/>` };
}

type InlineItem = Extract<FieldItem, { k: "inline" }>;

/** The look of a hint in a control that held words in look `rPr`: theirs, which the next words take, in its style. */
function hintLook(rPr: string, hint: Hint | null, w: W): string {
  if (hint?.style === undefined) return rPr;
  const style = `<${w.el("rStyle")} ${w.el("val")}="${hint.style}"/>`;
  const own = new RegExp(`<${w.el("rStyle")}\\b[^>]*/>`, "u");
  return rPr === "" ? `<${w.el("rPr")}>${style}</${w.el("rPr")}>` : rPr.replace(own, "").replace(/^<[^>]*>/u, (open) => `${open}${style}`);
}

/** Whether a control and all it shows is new and the author's own, as in a new item of a section, which a rejection takes whole. */
const isNew = (s: ConstructState, { slot, layout: { segments } }: InlineItem): boolean => {
  const own = (r: Revision | null): boolean => r?.kind === "ins" && ownBy(s.host.ctx.stamp)(r);
  return s.host.ctx.mode === "tracked" && own(slot.para.mark) && segments.every((x) => "leaf" in x && x.leaf.revs.some(own));
};

/** A run at the end of a control that no decision takes: a control with nothing left in it goes with what was decided. */
function lastingRun(s: ConstructState, { n, slot, layout }: InlineItem, hint: Hint | null): XmlSplice {
  const { props, at } = slot.control;
  // A control round the whole paragraph holds its runs in that.
  const holder = at < slot.para.at ? slot.para.at : props.content;
  const end = n.t.start[n.t.pair[holder] ?? holder] ?? 0;
  const first = layout.segments.find((x) => x.k === "text" || x.k === "char");
  const look = valueProps(s.host.wdoc.sheet, n, first?.k === "text" || first?.k === "char" ? first.leaf.run : undefined);
  const w = wAt(n.t, props.content);
  return { from: end, to: end, text: newRun(w, hintLook(look, hint, w), hint?.words ?? "") };
}

/**
 * An emptied control. Written direct, or new, it shows its hint again, as Word has it; tracked, nothing, as Word keeps
 * no revision of the hint's flag.
 */
function emptied(s: ConstructState, item: InlineItem): { readonly splices: XmlSplice[]; readonly shows: string } {
  const { n } = item;
  const { props } = item.slot.control;
  const isFresh = isNew(s, item);
  const hint = (s.host.ctx.mode === "direct" || isFresh) && props.pr >= 0 ? hintOf(s.host.state.doc, s.host.wdoc, n, props) : null;
  const w = wAt(n.t, props.content);
  const flag = hint === null ? [] : [hintFlag(n, props, w)];
  // The hint of a new control is as new as that, in the place of the words it came with.
  if (isFresh) return { splices: [...inlineSplices(s, { ...item, text: hint?.words ?? "" }, "", (rPr) => hintLook(rPr, hint, w)), ...flag], shows: hint?.words ?? "" };
  return { splices: [...inlineSplices(s, item), ...(item.layout.segments.length === 0 ? [] : [lastingRun(s, item, hint)]), ...flag], shows: hint?.words ?? "" };
}

/** What line `k` of a control's new words looks like: the paragraph it stands in the place of, and that one's first words. */
function paragraphLook(s: ConstructState, { n, slot }: Extract<FieldItem, { k: "block" }>, k: number): ParagraphLike {
  const paras = slot.sdt.blocks.flatMap((b) => (b.k === "p" ? [b] : []));
  const like = paras[Math.min(k, paras.length - 1)];
  if (like === undefined) return null;
  const pPr = child(n, like.at, "w:pPr");
  const source = (el: number): string => n.t.source.slice(elementRange(n.t, el).from, elementRange(n.t, el).to);
  const props = pPr < 0 ? [] : children(n, pPr).filter((c) => !["w:rPr", "w:pStyle", "w:sectPr", "w:pPrChange"].includes(n.name[c] ?? ""));
  const run = like.pieces.find((p) => p.k === "text");
  const rPr = ownLook(n, slot.sdt.props) ?? valueProps(s.host.wdoc.sheet, n, run?.k === "text" ? run.run : undefined);
  const each = rPr.replace(/^<[^>]*>|<\/[^>]*>$/gu, "").match(/<([\w.-]+:[\w.-]+)\b(?:[^>]*\/>|[^>]*>.*?<\/\1>)/gsu) ?? [];
  return { style: like.styleId, look: { pPr: props.map(source).join(""), run: each.map((xml) => ({ name: /^<([\w.:-]+)/u.exec(xml)?.[1] ?? "", xml })) } };
}

function splicesOf(s: ConstructState, item: FieldItem, plan: FieldPlan): { readonly splices: XmlSplice[]; readonly at: number; readonly shows: string | boolean } {
  if (item.k === "tick") return { splices: tickSplices(item.n, item.box, item.checked), at: item.box.at, shows: item.checked };
  if (item.k === "typed" || item.k === "chosen") return { splices: olderWritten(s, item), at: item.field.at, shows: olderWords(item) };
  if (item.k === "block") {
    const splices: XmlSplice[] = [];
    writeBlock(s, item, plan.op, item.target.story.story.part, splices, (k) => paragraphLook(s, item, k));
    return { splices, at: item.slot.sdt.at, shows: item.blocks.map((b) => b.text).join("\n") };
  }
  if (item.k === "merge") return { splices: [], at: -1, shows: "" };
  const { at, props } = item.slot.control;
  if (item.text === "" && props.content >= 0) return { ...emptied(s, item), at };
  // One that held nothing has nothing left again once the change is rejected.
  const bare = props.content >= 0 && !isNew(s, item) && !item.layout.segments.some((x) => x.k !== "gone");
  return { splices: inlineSplices(s, item, bare ? newRun(wAt(item.n.t, props.content), "", "") : ""), at, shows: item.text };
}

export function writeField(s: ConstructState, plan: FieldPlan): void {
  for (const splice of plan.data?.splices ?? []) s.propertyEdit(plan.data?.part as PartName, splice);
  for (const { field, items } of plan.filled)
    for (const item of items) {
      const { splices, at, shows } = splicesOf(s, item, plan);
      s.host.part(item.target.story.story.part).splices.push(...splices);
      const had = s.shown.get(item.target.anchor) ?? { target: item.target, op: plan.op, now: new Map<number, string | boolean>() };
      if (at >= 0) had.now.set(at, shows);
      s.shown.set(item.target.anchor, had);
      const [before, after] = [String(field.value), String(item.k === "tick" ? item.checked : item.k === "block" ? item.blocks.map((b) => b.text).join("\n") : item.text)];
      s.declare({ op: plan.op, kind: item.k === "tick" ? "control" : "fill", on: item.target.anchor, key: field.tag, before, after });
    }
}

/** What each block the fields' plans wrote in reads now, whole. */
export function finishFields(s: ConstructState, plans: readonly ConstructPlan[]): void {
  if (!plans.some((p) => p.k === "field")) return;
  for (const [anchor, { target, op, now }] of s.shown) {
    const read = readsWith(s, target, now);
    s.region(anchor, op, read?.before ?? "", read === null ? null : { from: 0, to: read.before.length, text: read.after });
  }
}

function readsWith(s: ConstructState, { block }: Target, now: Values): { readonly before: string; readonly after: string } | null {
  const { body, source } = block;
  if (body.k === "text" && source.k === "p") return { before: body.text, after: present(piecesWith(source.para.pieces, now), s.host.wdoc).text };
  // A control left with one paragraph of several is that paragraph's field (wml/held.ts); tracked, it has the struck ones too.
  const words = source.k === "sdt" && source.sdt.blocks.length > 1 && s.host.ctx.mode === "direct" ? now.get(source.sdt.at) : undefined;
  if (source.k === "sdt" && typeof words === "string" && !words.includes("\n") && holdsLine({ ...source.sdt.props, placeholder: false }))
    return { before: "", after: atomToken(`control ${quote(words)}`) };
  if (source.k !== "object" || !isTextBox(body)) return null;
  return { before: shownText(body), after: boxWords(blocksWith(source.piece.inner, now)).map(wordsAlone).join("\n") };
}

export interface Shown {
  readonly target: Target;
  readonly op: OpId;
  readonly now: Map<number, string | boolean>;
}
export type ShownBy = Map<AnchorId, Shown>;
