// A FieldPlan written: each place of the field by the writer of its kind (constructs/write-fill.ts, write-older.ts,
// write-check.ts), and what each block that shows one then reads, worked out from its pieces with the new values in them.
import type { AnchorId, OpId } from "@agentic-office/types";
import type { ConstructState } from "../constructs/host.ts";
import type { ConstructPlan } from "../constructs/resolve.ts";
import { tickSplices } from "../constructs/write-check.ts";
import { inlineSplices, writeBlock } from "../constructs/write-fill.ts";
import { olderWords, olderWritten } from "../constructs/write-older.ts";
import type { Target } from "../ops/targets.ts";
import { boxWords, isTextBox, shownText } from "../projection/box-words.ts";
import { atomToken, quote } from "../projection/coverage.ts";
import { present } from "../projection/present.ts";
import { wordsAlone } from "@agentic-office/contracts/marks";
import { newRun, wAt, type W } from "../revisions/write/xml.ts";
import { holdsLine } from "../wml/held.ts";
import { child, type ControlProps, type Named, type Piece, type WBlock } from "../wml/index.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";
import { hintOf, type Hint } from "./hint.ts";
import type { FieldItem, FieldPlan } from "./resolve.ts";

/** What the control or older field at a token shows once written. */
type Values = ReadonlyMap<number, string | boolean>;

const leaf = (text: string): Piece => ({ k: "text", text, run: -1, el: -1, revs: [], props: {}, direct: {}, rStyle: null, format: null });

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
      return { ...p, children: value === "" ? [] : [leaf(value)] };
    }
    if (value === undefined) return { ...p, result: piecesWith(p.result, now) };
    if (typeof value === "boolean") return { ...p, box: value };
    if (p.form?.k === "list") return { ...p, form: { ...p.form, chosen: p.form.entries.indexOf(value) } };
    return { ...p, result: [leaf(value)] };
  });
}
function blocksWith(blocks: readonly WBlock[], now: Values): WBlock[] {
  return blocks.map((b): WBlock => {
    if (b.k === "p") return { ...b, pieces: piecesWith(b.pieces, now) };
    if (b.k === "sdt") return { ...b, blocks: blocksWith(b.blocks, now) };
    return { ...b, rows: b.rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, blocks: blocksWith(c.blocks, now) })) })) };
  });
}

/** What stands in a control's properties before w:showingPlcHdr (CT_SdtPr, ECMA-376 17.5.2.38). */
const BEFORE_FLAG = ["w:rPr", "w:alias", "w:tag", "w:id", "w:lock", "w:placeholder", "w:temporary"];

/** The flag that the words of a control are its hint and none of a person's. */
function hintFlag(n: Named, props: ControlProps, w: W): XmlSplice {
  const last = Math.max(...BEFORE_FLAG.map((name) => child(n, props.pr, name)));
  const at = last < 0 ? (n.t.start[props.pr + 1] ?? 0) : elementRange(n.t, last).to;
  return { from: at, to: at, text: `<${w.el("showingPlcHdr")}/>` };
}

type InlineItem = Extract<FieldItem, { k: "inline" }>;

/** A run at the end of a control that no decision takes: a control with nothing left in it goes with what was decided. */
function lastingRun({ n, slot }: InlineItem, hint: Hint | null = null): XmlSplice {
  const { props, at } = slot.control;
  // A control round the whole paragraph holds its runs in that.
  const holder = at < slot.para.at ? slot.para.at : props.content;
  const end = n.t.start[n.t.pair[holder] ?? holder] ?? 0;
  return { from: end, to: end, text: newRun(wAt(n.t, props.content), hint?.rPr ?? "", hint?.words ?? "") };
}

/**
 * An emptied control. Written direct, it shows its hint again, as Word has it; tracked, nothing, as Word keeps no
 * revision of the hint's flag.
 */
function emptied(s: ConstructState, item: InlineItem): { readonly splices: XmlSplice[]; readonly shows: string } {
  const { n } = item;
  const { props } = item.slot.control;
  const hint = s.host.ctx.mode === "direct" && props.pr >= 0 ? hintOf(s.host.state.doc, s.host.wdoc, n, props) : null;
  const flag = hint === null ? [] : [hintFlag(n, props, wAt(n.t, props.content))];
  return { splices: [...inlineSplices(s, item), ...(item.layout.segments.length === 0 ? [] : [lastingRun(item, hint)]), ...flag], shows: hint?.words ?? "" };
}

function splicesOf(s: ConstructState, item: FieldItem, plan: FieldPlan): { readonly splices: XmlSplice[]; readonly at: number; readonly shows: string | boolean } {
  if (item.k === "tick") return { splices: tickSplices(item.n, item.box, item.checked), at: item.box.at, shows: item.checked };
  if (item.k === "typed" || item.k === "chosen") return { splices: olderWritten(s, item), at: item.field.at, shows: olderWords(item) };
  if (item.k === "block") {
    const splices: XmlSplice[] = [];
    writeBlock(s, item, plan.op, item.target.story.story.part, splices);
    return { splices, at: item.slot.sdt.at, shows: item.blocks.map((b) => b.text).join("\n") };
  }
  if (item.k === "merge") return { splices: [], at: -1, shows: "" };
  const { at, props } = item.slot.control;
  if (item.text === "" && props.content >= 0) return { ...emptied(s, item), at };
  // One that held nothing has nothing left again once the change is rejected.
  const bare = props.content >= 0 && !item.layout.segments.some((x) => x.k !== "gone");
  return { splices: inlineSplices(s, item, bare ? newRun(wAt(item.n.t, props.content), "", "") : ""), at, shows: item.text };
}

export function writeField(s: ConstructState, plan: FieldPlan): void {
  for (const item of plan.items) {
    const { splices, at, shows } = splicesOf(s, item, plan);
    s.host.part(item.target.story.story.part).splices.push(...splices);
    const had = s.shown.get(item.target.anchor) ?? { target: item.target, op: plan.op, now: new Map<number, string | boolean>() };
    if (at >= 0) had.now.set(at, shows);
    s.shown.set(item.target.anchor, had);
    const [before, after] = [String(plan.field.value), String(item.k === "tick" ? item.checked : item.k === "block" ? item.blocks.map((b) => b.text).join("\n") : item.text)];
    s.declare({ op: plan.op, kind: item.k === "tick" ? "control" : "fill", on: item.target.anchor, key: plan.field.tag, before, after });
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
