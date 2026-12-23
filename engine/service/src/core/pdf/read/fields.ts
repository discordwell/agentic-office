// The AcroForm tree's terminal fields (ISO 32000-2 12.7.4): full names, inherited /FT and /Ff, and widgets. Signatures,
// page widgets and hidden fields need this before the form model; core/pdf/form builds its fields on the same walk.
import type { ObjRef } from "@agentic-office/types";
import { dictOf, refOf, type ObjectDoc, type PdfDict, type PdfValue } from "../objects/index.ts";
import type { TerminalField } from "./model.ts";
import { arrayAt, catalogOf, dictAt, resolve, textString } from "./values.ts";

interface Inherited {
  readonly name: string;
  readonly type: string | null;
  readonly flags: number;
}

/** Whether an annotation is a box of a form's field. */
export const isWidget = (dict: PdfDict): boolean => {
  const s = dict.get("Subtype");
  return s?.t === "name" && s.v === "Widget";
};

/** A kid with a /T, or with field keys and no widget subtype, is a field; any other kid is a widget. */
function isField(doc: ObjectDoc, dict: PdfDict): boolean {
  if (dict.has("T")) return true;
  if (isWidget(dict)) return false;
  return arrayAt(doc, { t: "dict", v: dict }, "Kids").length > 0 || dict.has("FT");
}

export function terminalFields(doc: ObjectDoc): TerminalField[] {
  const form = dictAt(doc, catalogOf(doc), "AcroForm");
  const out: TerminalField[] = [];
  const seen = new Set<ObjRef>();
  const walk = (value: PdfValue, parent: Inherited, depth: number): void => {
    const ref = refOf(value);
    if (ref === null || seen.has(ref) || depth > 32) return;
    seen.add(ref);
    const dict = dictOf(resolve(doc, value));
    if (dict === null) return;
    const t = resolve(doc, dict.get("T"));
    const partial = t?.t === "str" ? textString(t.v) : null;
    const ft = resolve(doc, dict.get("FT"));
    const ff = resolve(doc, dict.get("Ff"));
    const here: Inherited = {
      name:
        partial === null ? parent.name : parent.name === "" ? partial : `${parent.name}.${partial}`,
      type: ft?.t === "name" ? ft.v : parent.type,
      flags: ff?.t === "num" ? ff.v : parent.flags,
    };
    const kids = arrayAt(doc, { t: "dict", v: dict }, "Kids");
    const fieldKids = kids.filter((k) => {
      const d = dictOf(resolve(doc, k));
      return d !== null && isField(doc, d);
    });
    if (fieldKids.length > 0) {
      for (const k of fieldKids) walk(k, here, depth + 1);
      return;
    }
    const widgets = kids.flatMap((k) => (k.t === "ref" ? [k.v] : []));
    out.push({
      ref,
      fullName: here.name,
      type: here.type,
      flags: here.flags,
      widgets: widgets.length > 0 ? widgets : isWidget(dict) || dict.has("Rect") ? [ref] : [],
    });
  };
  for (const f of arrayAt(doc, form === null ? null : { t: "dict", v: form }, "Fields"))
    walk(f, { name: "", type: null, flags: 0 }, 0);
  return out;
}
