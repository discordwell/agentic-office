// A field's widgets (ISO 32000-2 12.5.6.19): where each sits in user and display space, whether a person can see it,
// its on-state, whether it has a normal appearance, and its look from /DA, /Q and /MK.
import type { FieldKind, WidgetLook, WidgetModel } from "@agentic-office/contracts";
import type { AnchorId, ObjRef } from "@agentic-office/types";
import { dictOf, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import {
  at,
  resolve,
  textString,
  toDisplay,
  type PageNode,
  type TerminalField,
} from "../read/index.ts";
import { boxOf } from "../read/pages.ts";
import { numbers } from "../read/values.ts";
import { widgetVisibility } from "../read/widgets.ts";
import { inherited } from "./fields.ts";

/** An operator that paints: text, a path's fill or stroke, an image or a shading. */
export const PAINTS: RegExp = /(?:^|\s)(?:Tj|TJ|'|"|f\*?|F|S|s|B\*?|b\*?|Do|sh|BI)(?=\s|$)/u;

/** A drawing's operators and operands with its strings and array brackets blanked, so a string reads as no operator. */
export const opsOf = (data: Uint8Array): string =>
  new TextDecoder("latin1")
    .decode(data)
    .replace(/\((?:\\[\s\S]|[^\\)])*\)|<[0-9a-fA-F\s]*>/gu, " ")
    .replace(/[[\]]/gu, " ");

/** Whether a look's stream paints anything; one that cannot be decoded counts as painting. */
function paints(doc: ObjectDoc, look: PdfValue | undefined): boolean {
  const ref = refOf(look ?? null);
  const data = ref === null ? null : doc.decoded(ref);
  if (!(data instanceof Uint8Array)) return true;
  return PAINTS.test(opsOf(data));
}

/**
 * The states a button widget's /AP /N (else /D) names other than Off: its on-states, those that paint first. A box
 * with two such states, one that draws nothing, is ticked by the one that draws a mark (with no Off).
 */
export function onStatesOf(doc: ObjectDoc, widget: ObjRef): string[] {
  const ap = at(doc, { t: "ref", v: widget }, "AP");
  const states = dictOf(at(doc, ap, "N")) ?? dictOf(at(doc, ap, "D"));
  if (states === null || at(doc, ap, "N")?.t === "stream") return [];
  const on = [...states.keys()].filter((k) => k !== "Off");
  if (on.length < 2) return on;
  const marked = on.filter((k) => paints(doc, states.get(k)));
  return [...marked, ...on.filter((k) => !marked.includes(k))];
}

/** A widget's on-states after the first that draw nothing: looks of its off state under another name. */
export function blankOnStates(doc: ObjectDoc, widget: ObjRef): string[] {
  const [first, ...rest] = onStatesOf(doc, widget);
  const states = dictOf(at(doc, at(doc, { t: "ref", v: widget }, "AP"), "N"));
  if (first === undefined || states === null || !paints(doc, states.get(first))) return [];
  return rest.filter((k) => !paints(doc, states.get(k)));
}

const asOf = (doc: ObjectDoc, widget: ObjRef): string | null => {
  const v = at(doc, { t: "ref", v: widget }, "AS");
  return v?.t === "name" ? v.v : null;
};

function appearanceOf(doc: ObjectDoc, widget: ObjRef): WidgetModel["appearance"] {
  const n = at(doc, at(doc, { t: "ref", v: widget }, "AP"), "N");
  if (n?.t === "stream") return "present";
  const d = dictOf(n);
  return d !== null && [...d.values()].some((v) => resolve(doc, v)?.t === "stream")
    ? "present"
    : "missing";
}

const hex = (n: number): string =>
  Math.round(Math.min(1, Math.max(0, n)) * 255)
    .toString(16)
    .padStart(2, "0");

/** A colour of 0, 1, 3 or 4 components (gray, RGB, CMYK) as "#rrggbb"; null for none. */
export function colorOf(c: readonly number[]): string | null {
  if (c.length === 1) return `#${hex(c[0] ?? 0).repeat(3)}`;
  if (c.length === 3) return `#${c.map(hex).join("")}`;
  if (c.length === 4) {
    const [cy = 0, m = 0, y = 0, k = 0] = c;
    return `#${hex((1 - cy) * (1 - k))}${hex((1 - m) * (1 - k))}${hex((1 - y) * (1 - k))}`;
  }
  return null;
}

/** /DA's font, size and fill colour: the last Tf and the last g, rg or k in its operators. */
export function parseDa(da: string): { fontName: string; size: number; color: string } {
  const tokens = da.match(/\/[^\s/[\]()<>]+|[-+]?\d*\.?\d+|[A-Za-z]+/gu) ?? [];
  let fontName = "";
  let size = 0;
  let color = "#000000";
  const stack: string[] = [];
  for (const t of tokens) {
    if (t === "Tf") {
      size = Number(stack.at(-1) ?? 0);
      fontName = (stack.at(-2) ?? "").replace(/^\//u, "");
    } else if (t === "g" || t === "rg" || t === "k") {
      const n = { g: 1, rg: 3, k: 4 }[t];
      color = colorOf(stack.slice(-n).map(Number)) ?? color;
    }
    if (/^[A-Za-z]+$/u.test(t)) stack.length = 0;
    else stack.push(t);
  }
  return { fontName, size, color };
}

const numbersAt = (doc: ObjectDoc, v: PdfValue | null, key: string): number[] =>
  numbers(doc, at(doc, v, key)) ?? [];

const strOf = (v: PdfValue | null): Uint8Array | null => (v?.t === "str" ? v.v : null);

/** The /DA bytes a widget's text is drawn by: its own, else its field's or a parent's, else the form's. */
export const daBytes = (
  doc: ObjectDoc,
  widget: ObjRef,
  field: ObjRef,
  form: PdfValue | null,
): Uint8Array | null =>
  strOf(at(doc, { t: "ref", v: widget }, "DA")) ??
  strOf(inherited(doc, field, "DA")) ??
  strOf(at(doc, form, "DA"));

/** The widget's look: its /DA by daBytes, /Q found the same way, /MK's rotation and colours. */
function lookOf(doc: ObjectDoc, widget: ObjRef, field: ObjRef, form: PdfValue | null): WidgetLook {
  const w: PdfValue = { t: "ref", v: widget };
  const raw = daBytes(doc, widget, field, form);
  const da = raw === null ? null : textString(raw);
  const parsed = parseDa(da ?? "");
  const fonts = at(doc, at(doc, form, "DR"), "Font");
  const q = at(doc, w, "Q") ?? inherited(doc, field, "Q") ?? at(doc, form, "Q");
  const mk = at(doc, w, "MK");
  const r = at(doc, mk, "R");
  const rotate = r?.t === "num" ? (((Math.round(r.v / 90) * 90) % 360) + 360) % 360 : 0;
  const border = numbersAt(doc, mk, "BC");
  const fill = numbersAt(doc, mk, "BG");
  return {
    da,
    font: refOf(dictOf(fonts)?.get(parsed.fontName)),
    fontName: parsed.fontName,
    size: parsed.size,
    color: parsed.color,
    quadding: q?.t === "num" && (q.v === 1 || q.v === 2) ? q.v : 0,
    rotate: rotate as WidgetLook["rotate"],
    border: border.length === 0 ? null : colorOf(border),
    fill: fill.length === 0 ? null : colorOf(fill),
  };
}

export interface WidgetPlace {
  readonly model: WidgetModel;
  /** 0-based page in tree order. */
  readonly page: number;
}
/** A terminal field with its anchor, kind and the widgets that sit on pages: what the rest of the form reads. */
export interface FieldBase {
  readonly field: TerminalField;
  readonly anchor: AnchorId;
  readonly kind: FieldKind;
  readonly widgets: readonly WidgetPlace[];
}

/** Each of a field's widgets that sits on a page, in its /Kids order. */
export function widgetsOf(
  doc: ObjectDoc,
  input: {
    readonly field: ObjRef;
    readonly widgets: readonly ObjRef[];
    readonly button: boolean;
    readonly nodes: readonly PageNode[];
    readonly pageOf: ReadonlyMap<ObjRef, number>;
    readonly form: PdfValue | null;
  },
): WidgetPlace[] {
  return input.widgets.flatMap((ref) => {
    const page = input.pageOf.get(ref);
    const node = page === undefined ? undefined : input.nodes[page];
    if (page === undefined || node === undefined) return [];
    const box = boxOf(doc, at(doc, { t: "ref", v: ref }, "Rect")) ?? [0, 0, 0, 0];
    const on = input.button ? onStatesOf(doc, ref)[0] : undefined;
    const model: WidgetModel = {
      ref,
      page: node.key,
      box,
      rect: toDisplay(node, box),
      visible: widgetVisibility(doc, ref, node),
      onState: on === undefined ? null : `/${on}`,
      appearance: appearanceOf(doc, ref),
      look: lookOf(doc, ref, input.field, input.form),
    };
    return [{ model, page }];
  });
}

/** The /AS of each widget, for a button whose field has no /V. */
export const widgetStates = (doc: ObjectDoc, widgets: readonly ObjRef[]): (string | null)[] =>
  widgets.map((w) => asOf(doc, w));
