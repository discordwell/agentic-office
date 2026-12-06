// A form's calculations: each field's /AA /C script as Acrobat's built-in simple calculation over the fields it names,
// which the core computes after a fill, or as a script it never runs, with the fields its text quotes; and /CO, the
// order Acrobat computes them in. A name in AFSimple_Calculate's list also names every field under it.
import type { FieldCalc } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { arrayOf, refOf, type ObjectDoc, type PdfValue } from "../objects/index.ts";
import { at, type TerminalField } from "../read/index.ts";
import { calcOf, fieldScripts } from "./actions.ts";

interface Named {
  readonly field: TerminalField;
  readonly anchor: AnchorId;
}

function named(fields: readonly Named[], name: string): AnchorId[] {
  return fields.flatMap((f) =>
    f.field.fullName === name || f.field.fullName.startsWith(`${name}.`) ? [f.anchor] : [],
  );
}

/** One field's calculation from its script; a simple one naming a field the form lacks is not computed. */
export function calcFor(fields: readonly Named[], js: string): FieldCalc {
  const read = calcOf(js);
  if (read.kind === "simple") {
    const of = read.names.map((n) => named(fields, n));
    if (of.every((a) => a.length > 0)) return { kind: "simple", fn: read.fn, of: of.flat() };
  }
  const quoted = new Set(read.kind === "simple" ? read.names : read.quoted);
  return {
    kind: "script",
    mentions: fields.flatMap((f) => (quoted.has(f.field.fullName) ? [f.anchor] : [])),
  };
}

export function calcsOf(
  doc: ObjectDoc,
  fields: readonly Named[],
  form: PdfValue | null,
): { readonly byField: ReadonlyMap<AnchorId, FieldCalc>; readonly order: readonly AnchorId[] } {
  const byField = new Map<AnchorId, FieldCalc>();
  for (const f of fields) {
    const js = fieldScripts(doc, { t: "ref", v: f.field.ref }).c;
    if (js !== null) byField.set(f.anchor, calcFor(fields, js));
  }
  const byRef = new Map(fields.map((f) => [f.field.ref, f.anchor]));
  const order = (arrayOf(at(doc, form, "CO")) ?? []).flatMap((v) => {
    const ref = refOf(v);
    const a = ref === null ? undefined : byRef.get(ref);
    return a === undefined ? [] : [a];
  });
  return { byField, order };
}
