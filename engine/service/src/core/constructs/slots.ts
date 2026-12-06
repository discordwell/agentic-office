// The slots a template offers doc.fill: content controls by w:tag, MERGEFIELDs by name, and {{name}} tags in the
// text. Each is found in a block the view shows, so it has an anchor. A control inside a block control has none,
// and is not offered.
import type { SlotCandidate, SlotKind } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { BoundDoc } from "../anchors/bind.ts";
import type { ViewBlock } from "../projection/model.ts";
import {
  fieldName,
  type ControlProps,
  type Piece,
  type WPara,
  type WSdtBlock,
} from "../wml/index.ts";
import { wrappersIn } from "./edges.ts";
import { byNearness } from "./bookmarks.ts";

export interface SlotAt {
  readonly anchor: AnchorId;
  /** Index into bound.stories, and the block's index in it. */
  readonly story: number;
  readonly block: number;
}
export type Slot =
  | (SlotAt & {
      readonly by: "control";
      readonly name: string;
      readonly where: "inline";
      readonly para: WPara;
      readonly control: Extract<Piece, { k: "control" }>;
    })
  | (SlotAt & {
      readonly by: "control";
      readonly name: string;
      readonly where: "block";
      readonly sdt: WSdtBlock;
    })
  | (SlotAt & {
      readonly by: "merge_field";
      readonly name: string;
      readonly para: WPara;
      readonly field: Extract<Piece, { k: "field" }>;
    })
  | (SlotAt & {
      readonly by: "tag";
      readonly name: string;
      readonly from: number;
      readonly to: number;
    });

/** {{name}}: two braces, a name of anything but braces, two braces. Spaces inside the braces are not the name's. */
export const TAG: RegExp = /\{\{\s*([^{}]+?)\s*\}\}/gu;

/** A MERGEFIELD's name: its first argument, without quotes. */
export function mergeFieldName(instr: string): string | null {
  if (fieldName(instr) !== "MERGEFIELD") return null;
  const m = /^\s*\S+\s+(?:"([^"]*)"|([^\s\\]+))/u.exec(instr);
  const name = m?.[1] ?? m?.[2] ?? "";
  return name === "" ? null : name;
}

function fieldsIn(pieces: readonly Piece[]): Extract<Piece, { k: "field" }>[] {
  const out: Extract<Piece, { k: "field" }>[] = [];
  for (const p of pieces) {
    if (p.k === "field") out.push(p);
    else if (p.k === "link" || p.k === "control") out.push(...fieldsIn(p.children));
  }
  return out;
}

/** A control's fill name: its w:tag; a control bound to a file property, as a header's title is, by its title too. */
const slotName = (props: ControlProps): string =>
  props.tag ?? (props.property === null ? null : props.title) ?? "";

function blockSlots(b: ViewBlock, at: SlotAt): Slot[] {
  const out: Slot[] = [];
  if (b.source.k === "sdt") {
    const sdt = b.source.sdt;
    const name = sdt.props.tag ?? "";
    if (name !== "") out.push({ ...at, by: "control", name, where: "block", sdt });
    return out;
  }
  if (b.source.k !== "p" || b.body.k !== "text") return out;
  const para = b.source.para;
  for (const control of wrappersIn(para.pieces))
    if (control.k === "control" && slotName(control.props) !== "")
      out.push({
        ...at,
        by: "control",
        name: slotName(control.props),
        where: "inline",
        para,
        control,
      });
  for (const field of fieldsIn(para.pieces)) {
    const name = mergeFieldName(field.instr);
    if (name !== null) out.push({ ...at, by: "merge_field", name, para, field });
  }
  for (const m of b.body.text.matchAll(TAG)) {
    const from = m.index;
    out.push({ ...at, by: "tag", name: m[1] ?? "", from, to: from + m[0].length });
  }
  return out;
}

/** Every slot of the document, in story and block order. */
export function slotsOf(bound: BoundDoc): Slot[] {
  const out: Slot[] = [];
  bound.stories.forEach((s, story) =>
    s.story.blocks.forEach((b, block) => {
      const anchor = s.anchors[block];
      if (anchor !== undefined) out.push(...blockSlots(b, { anchor, story, block }));
    }),
  );
  return out;
}

const KIND: Readonly<Record<ControlProps["kind"], SlotKind | null>> = {
  rich_text: "rich_text",
  plain_text: "plain_text",
  combo_box: "combo_box",
  drop_down: "drop_down",
  date: "date",
  checkbox: null,
  picture: null,
  repeating_section: null,
  other: null,
};

/** A slot's kind as the outline lists it, or null for a kind no fill writes. */
export function slotKind(s: Slot): SlotKind | null {
  if (s.by === "tag") return "tag";
  if (s.by === "merge_field") return s.field.construct === "field.complex" ? "merge_field" : null;
  const props = s.where === "block" ? s.sdt.props : s.control.props;
  // A control bound to a file property is filled with its property (write-fill.ts); Word refills any other bound one.
  if (props.bound && (props.property === null || s.where === "block")) return null;
  // A date is written in the control's format, so one that names none is not filled.
  if (props.kind === "date" && (props.date?.format ?? null) === null) return null;
  return s.where === "block" ? (props.kind === "rich_text" ? "block" : null) : KIND[props.kind];
}

/** A date picker a fill takes: the title or name it goes by, and the format it shows its date in. */
export interface DateForm {
  readonly name: string;
  readonly format: string;
}

/** The date pickers among these blocks that a fill takes, in order (the folder's guide names their formats). */
export function dateForms(blocks: readonly ViewBlock[]): DateForm[] {
  // Where a block sits does not change its slots' kinds.
  const at: SlotAt = { anchor: "" as AnchorId, story: -1, block: -1 };
  return blocks.flatMap((b) =>
    blockSlots(b, at).flatMap((s) =>
      s.by === "control" && s.where === "inline" && slotKind(s) === "date"
        ? [{ name: s.control.props.title ?? s.name, format: s.control.props.date?.format ?? "" }]
        : [],
    ),
  );
}

/** The names doc.fill takes, each with its kind, title and first anchor, in document order. */
export function fillable(slots: readonly Slot[]): SlotCandidate[] {
  const out: SlotCandidate[] = [];
  for (const s of slots) {
    const kind = slotKind(s);
    if (kind === null || out.some((c) => c.name === s.name && c.kind === kind)) continue;
    const title =
      s.by === "control" ? (s.where === "block" ? s.sdt.props.title : s.control.props.title) : null;
    out.push({ name: s.name, kind, title, anchor: s.anchor });
  }
  return out;
}

/** The fillable names nearest `name`, nearest first. */
export function nearestSlots(name: string, slots: readonly Slot[]): SlotCandidate[] {
  const all = fillable(slots);
  const order = byNearness(
    name,
    all.map((c) => c.name),
  );
  return order
    .flatMap((n) => all.filter((c) => c.name === n))
    .filter((c, k, xs) => xs.indexOf(c) === k);
}
