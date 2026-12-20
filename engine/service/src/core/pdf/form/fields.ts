// A terminal field's own facts (ISO 32000-2 12.7.4): its kind from /FT and /Ff, its flags, /MaxLen, its value and
// default, and the options of a choice field. /FT, /Ff, /V, /DV, /DA, /Q, /MaxLen and /Opt are read from the field,
// else from the nearest parent that holds them, as viewers inherit them.
import type {
  ChoiceOption,
  FieldFlags,
  FieldKind,
  FieldValue,
} from "@agentic-office/contracts";
import type { ObjRef, SigKey } from "@agentic-office/types";
import { dictOf, refOf, refParts, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { resolve, textString, type TerminalField } from "../read/index.ts";

/** A key of the field, else of its nearest parent: 12.7.4.1's inheritance, which viewers apply to more keys. */
export function inherited(doc: ObjectDoc, field: ObjRef, key: string): PdfValue | null {
  let at: PdfValue | null = { t: "ref", v: field };
  for (let depth = 0; depth < 32 && at !== null; depth++) {
    const dict = dictOf(resolve(doc, at));
    if (dict === null) return null;
    const own = dict.get(key);
    if (own !== undefined) return resolve(doc, own);
    at = dict.get("Parent") ?? null;
  }
  return null;
}

const bit = (flags: number, n: number): boolean => (flags & (1 << (n - 1))) !== 0;

/** The kind 12.7.5 gives a field type and its flags; null for a field with no /FT, which no viewer fills. */
export function kindOf(f: TerminalField): FieldKind | null {
  if (f.type === "Tx") return "text";
  if (f.type === "Ch") return bit(f.flags, 18) ? "combo" : "list";
  if (f.type === "Sig") return "signature";
  if (f.type === "Btn")
    return bit(f.flags, 17) ? "push_button" : bit(f.flags, 16) ? "radio" : "checkbox";
  return null;
}

/** /Ff by bit, read for the field's type: bit 26 is RichText on a text field and RadiosInUnison on a button. */
export function flagsOf(f: TerminalField): FieldFlags {
  const n = f.flags;
  const tx = f.type === "Tx";
  const ch = f.type === "Ch";
  const btn = f.type === "Btn";
  return {
    readOnly: bit(n, 1),
    required: bit(n, 2),
    noExport: bit(n, 3),
    multiline: tx && bit(n, 13),
    comb: tx && bit(n, 25),
    password: tx && bit(n, 14),
    fileSelect: tx && bit(n, 21),
    richText: tx && bit(n, 26),
    editable: ch && bit(n, 19),
    multiSelect: ch && bit(n, 22),
    noToggleToOff: btn && bit(n, 15),
    radiosInUnison: btn && bit(n, 26),
  };
}

const text = (v: PdfValue | null): string | null => {
  if (v?.t === "str") return textString(v.v);
  if (v?.t === "name") return v.v;
  return null;
};

/** A text field's /V, which may be a string or, for rich text, a stream of plain text. */
function textValue(doc: ObjectDoc, v: PdfValue | null, ref: ObjRef | null): FieldValue {
  let t = text(v);
  if (v?.t === "stream" && ref !== null) {
    const data = doc.decoded(ref);
    t = data instanceof Uint8Array ? textString(data) : null;
  }
  return t === null || t === "" ? { v: "empty" } : { v: "text", text: t };
}

function chosenValue(v: PdfValue | null, doc: ObjectDoc): FieldValue {
  const items = v?.t === "array" ? v.v.map((x) => text(resolve(doc, x))) : [text(v)];
  const exports = items.filter((x): x is string => x !== null && x !== "");
  return exports.length === 0 ? { v: "empty" } : { v: "chosen", exports };
}

/** A button's state: /V when it names one, else the /AS of a widget that is on, else Off. */
function stateValue(v: PdfValue | null, widgetStates: readonly (string | null)[]): FieldValue {
  const name =
    v?.t === "name" ? v.v : (widgetStates.find((s) => s !== null && s !== "Off") ?? null);
  return name === null || name === "Off"
    ? { v: "state", on: false, state: "/Off" }
    : { v: "state", on: true, state: `/${name}` };
}

/** The signature dictionary's key, as core/pdf/sig names it: its object number, or its field's when direct. */
const sigKeyOf = (raw: PdfValue | undefined, field: ObjRef): SigKey =>
  String(refParts(refOf(raw) ?? field).num) as SigKey;

/** /V (or /DV) as a FieldValue; `widgetStates` are the widgets' /AS, which a button with no /V reads. */
export function valueOf(
  doc: ObjectDoc,
  f: TerminalField,
  kind: FieldKind,
  key: "V" | "DV",
  widgetStates: readonly (string | null)[],
): FieldValue {
  const v = inherited(doc, f.ref, key);
  switch (kind) {
    case "text": {
      const raw = dictOf(resolve(doc, { t: "ref", v: f.ref }))?.get(key);
      return textValue(doc, v, refOf(raw));
    }
    case "checkbox":
    case "radio":
      return stateValue(v, key === "V" ? widgetStates : []);
    case "combo":
    case "list":
      return chosenValue(v, doc);
    case "signature": {
      const raw = dictOf(resolve(doc, { t: "ref", v: f.ref }))?.get(key);
      return dictOf(v) === null ? { v: "empty" } : { v: "signed", by: sigKeyOf(raw, f.ref) };
    }
    case "push_button":
      return { v: "empty" };
  }
}

/** A choice field's /Opt: each item a string, or an [export, shown] pair. */
export function optionsOf(doc: ObjectDoc, field: ObjRef): ChoiceOption[] {
  const opt = inherited(doc, field, "Opt");
  if (opt?.t !== "array") return [];
  return opt.v.flatMap((item) => {
    const x = resolve(doc, item);
    if (x?.t === "array") {
      const e = text(resolve(doc, x.v[0]));
      const s = text(resolve(doc, x.v[1]));
      return e === null ? [] : [{ export: e, shown: s ?? e }];
    }
    const t = text(x);
    return t === null ? [] : [{ export: t, shown: t }];
  });
}

/**
 * The string /Opt holds an export in, as the file writes it, or null when no entry is that export. Poppler finds the
 * chosen option by comparing bytes, so a /V of other bytes for the same text chooses none.
 */
export function optionBytes(doc: ObjectDoc, field: ObjRef, exported: string): Uint8Array | null {
  const opt = inherited(doc, field, "Opt");
  if (opt?.t !== "array") return null;
  for (const item of opt.v) {
    const x = resolve(doc, item);
    const e = x?.t === "array" ? resolve(doc, x.v[0]) : x;
    if (e?.t === "str" && textString(e.v) === exported) return e.v;
  }
  return null;
}

/** /MaxLen when it is a positive whole number. */
export function maxLenOf(doc: ObjectDoc, field: ObjRef): number | null {
  const n = inherited(doc, field, "MaxLen");
  return n?.t === "num" && Number.isInteger(n.v) && n.v > 0 ? n.v : null;
}

/** /TU as stored, when it holds text. */
export function tooltipOf(doc: ObjectDoc, field: ObjRef): string | null {
  const own = dictOf(resolve(doc, { t: "ref", v: field }))?.get("TU");
  const t = text(resolve(doc, own));
  return t === null || t.trim() === "" ? null : t;
}
