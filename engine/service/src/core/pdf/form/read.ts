// readForm: the FormModel of a file, read against the pages, terminal fields and signatures that core/pdf/read found
// first. Each field gets its kind, flags, value, choices, widgets with their look, format and calculation from its
// scripts' AF calls, printed label, section, XFA node and FieldMDP locks; the fields are listed in reading order, and
// the lines their labels used are handed back to become form_area blocks.
import type { EngineDoc, FieldModel, SignatureModel } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { dictOf, type ObjectDoc } from "../objects/index.ts";
import {
  at,
  catalogOf,
  nameText,
  pageTree,
  type FormRead,
  type PdfFormInput,
} from "../read/index.ts";
import { fieldScripts, formatOf } from "./actions.ts";
import { calcsOf } from "./calc.ts";
import { flagsOf, inherited, kindOf, maxLenOf, optionsOf, tooltipOf, valueOf } from "./fields.ts";
import { formPlaces, type FieldPlaces } from "./form-places.ts";
import { widgetPages } from "./pages.ts";
import { readingOrder, sectionsOf } from "./sections.ts";
import { widgetsOf, widgetStates, type FieldBase } from "./widgets.ts";
import { readXfa } from "./xfa/layer.ts";

type EngineFields = Awaited<ReturnType<EngineDoc["formFields"]>>;

const PDFIUM_KINDS: Readonly<Record<FieldModel["kind"], string>> = {
  text: "text",
  checkbox: "checkbox",
  radio: "radio",
  combo: "combo",
  list: "list",
  push_button: "button",
  signature: "signature",
};

/** PDFium's form layer and the object tree give the same kind and, for a field that holds one, the same value. */
function agrees(engine: EngineFields, f: Pick<FieldModel, "fullName" | "kind" | "value">): boolean {
  const seen = engine.find((e) => e.fullName === f.fullName);
  if (seen === undefined || seen.kind !== PDFIUM_KINDS[f.kind]) return false;
  const v = f.value;
  switch (v.v) {
    case "empty":
      return seen.value === "" || seen.value === "Off" || f.kind === "push_button";
    case "text":
      return seen.value === v.text;
    case "state": {
      const state = v.on ? v.state.slice(1) : "Off";
      return seen.value === state || seen.value === nameText(state);
    }
    case "chosen":
      return v.exports.includes(seen.value);
    case "signed":
      return true;
  }
}

/** The FieldMDP locks that name a field: all, the listed fields and their kids, or all but those. */
function lockedBy(signatures: readonly SignatureModel[], fullName: string): FieldModel["lockedBy"] {
  return signatures.flatMap((s) => {
    const lock = s.lock;
    if (lock === null) return [];
    const named = lock.fields.some((n) => fullName === n || fullName.startsWith(`${n}.`));
    return lock.action === "All" || (lock.action === "Include") === named ? [s.key] : [];
  });
}

/** Combo and list: /Opt. A checkbox: its on-states. A radio: each button's on-state with the words printed by it. */
function choicesOf(doc: ObjectDoc, b: FieldBase, places: FieldPlaces): FieldModel["choices"] {
  if (b.kind === "combo" || b.kind === "list") return optionsOf(doc, b.field.ref);
  const states = b.widgets.flatMap((w) => (w.model.onState === null ? [] : [w.model.onState]));
  if (b.kind === "checkbox" && new Set(states).size <= 1)
    return [...new Set(states)].map((s) => ({ export: s, shown: s.slice(1) }));
  if (b.kind !== "radio" && b.kind !== "checkbox") return [];
  const opt = optionsOf(doc, b.field.ref);
  const listed = b.widgets.flatMap((w, i) => {
    const state = w.model.onState;
    if (state === null) return [];
    return [{ export: state, shown: places.wordsBy(w) ?? opt[i]?.shown ?? state.slice(1) }];
  });
  // Captions that repeat across different buttons name each by its export value too.
  const key = (s: string): string => s.trim().toLowerCase();
  const exportsOf = (shown: string): Set<string> =>
    new Set(listed.filter((c) => key(c.shown) === key(shown)).map((c) => c.export));
  return listed.map((c) =>
    exportsOf(c.shown).size > 1 && key(c.export.slice(1)) !== key(c.shown)
      ? { ...c, shown: `${c.shown} (${c.export.slice(1)})` }
      : c,
  );
}

function fieldModel(
  doc: ObjectDoc,
  b: FieldBase,
  parts: {
    readonly places: FieldPlaces;
    readonly signatures: readonly SignatureModel[];
    readonly engine: EngineFields;
    readonly calc: FieldModel["calc"];
    readonly xfaNode: FieldModel["xfaNode"];
  },
): FieldModel {
  const ref = b.field.ref;
  const value = valueOf(doc, b.field, b.kind, "V", widgetStates(doc, b.field.widgets));
  const scripts = fieldScripts(doc, { t: "ref", v: ref });
  const formatted = b.kind === "text" || b.kind === "combo";
  return {
    anchor: b.anchor,
    ref,
    fullName: b.field.fullName,
    kind: b.kind,
    value,
    defaultValue:
      inherited(doc, ref, "DV") === null ? null : valueOf(doc, b.field, b.kind, "DV", []),
    flags: flagsOf(b.field),
    maxLen: maxLenOf(doc, ref),
    choices: choicesOf(doc, b, parts.places),
    format: formatted ? formatOf(scripts.f, scripts.k) : null,
    calc: parts.calc,
    label: parts.places.labelOf(b.anchor),
    tooltip: tooltipOf(doc, ref),
    widgets: b.widgets.map((w) => w.model),
    lockedBy: lockedBy(parts.signatures, b.field.fullName),
    xfaNode: parts.xfaNode,
    readersAgree: agrees(parts.engine, { fullName: b.field.fullName, kind: b.kind, value }),
  };
}

export async function readForm(input: PdfFormInput): Promise<FormRead | null> {
  const { doc, engine, fields, signatures, anchors } = input;
  const form = at(doc, catalogOf(doc), "AcroForm");
  if (dictOf(form) === null) return null;
  const nodes = pageTree(doc);
  const pageOf = widgetPages(
    doc,
    nodes,
    fields.flatMap((f) => f.widgets),
  );
  const bases: FieldBase[] = fields.flatMap((field) => {
    const kind = kindOf(field);
    if (kind === null) return [];
    const button = kind === "checkbox" || kind === "radio";
    const widgets = widgetsOf(doc, {
      field: field.ref,
      widgets: field.widgets,
      button,
      nodes,
      pageOf,
      form,
    });
    const name = { words: field.fullName, before: "" };
    const anchor = anchors.anchorOf({ kind: "field", ref: field.ref }, name);
    return [{ field, anchor, kind, widgets }];
  });
  const places = await formPlaces({ doc, engine, nodes, pages: input.pages, bases });
  const engineFields = await engine.formFields();
  const xfa = readXfa(
    doc,
    bases.map((b) => ({ anchor: b.anchor, fullName: b.field.fullName, kind: b.kind })),
  );
  const calcs = calcsOf(doc, bases, form);
  // A field's own /AA /C comes first; a hybrid form's XFA calculate stands in where it has none.
  const calcOf = (a: AnchorId): FieldModel["calc"] =>
    calcs.byField.get(a) ?? xfa.calcs.byField.get(a) ?? null;
  const models = new Map<AnchorId, FieldModel>(
    bases.map((b) => [
      b.anchor,
      fieldModel(doc, b, {
        places,
        signatures,
        engine: engineFields,
        calc: calcOf(b.anchor),
        xfaNode: xfa.nodes.get(b.anchor) ?? { kind: "none" },
      }),
    ]),
  );
  const ordered = readingOrder(bases.map((b) => places.placed(b.anchor)));
  const need = at(doc, form, "NeedAppearances");
  return {
    form: {
      fields: ordered.flatMap((p) => {
        const m = models.get(p.anchor);
        return m === undefined ? [] : [m];
      }),
      sections: sectionsOf(ordered),
      calcOrder: [
        ...calcs.order,
        ...xfa.calcs.order.filter((a) => !calcs.byField.has(a) && !calcs.order.includes(a)),
      ],
      xfa: xfa.layer,
      needAppearances: need?.t === "bool" && need.v,
    },
    labelLines: places.labelLines(),
  };
}
