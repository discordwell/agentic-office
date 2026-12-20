// A form that sets /NeedAppearances asks every viewer to draw each widget itself from /V and /DA (ISO 32000-1
// 12.7.2), past the appearances a save draws: poppler, which Evince and Okular draw with, then lays a value out its
// own way and may draw a tick in a font the form's /DR lacks as none. A save that writes fields on a form no signature
// covers and no XFA layer draws takes the key out where every field then shows by an appearance of its own, which
// 12.7.2 asks be "consistent with the object's current value", so each viewer draws what the save drew. One widget
// the save leaves to the viewer keeps the key: a value or chosen row its look does not draw in its own fonts, a list
// whose look draws no rows, a state whose look draws no mark by itself, a caption a push button's look does not paint.
// A border or background /MK names is not judged: a widget the save draws keeps the frame its look drew
// (appearance.ts). Poppler draws a ticked box's mark itself in ZapfDingbats by the name /ZaDb, whatever its /DA and
// /MK /CA say, from the form's font list (/DR /Font, the fonts its fields are drawn in: ISO 32000-1 12.7.2, 12.7.3.3).
// Where the list lacks that name poppler adds it to its own copy of the /DR, which reaches the mark only when the list
// is written in the /DR; one in an object of its own is read again as written, and the mark draws as nothing. So
// where the key stays and the save ticks a box, a list in an object of its own gains ZapfDingbats as /ZaDb.
import type { FieldModel, WidgetModel } from "@agentic-office/contracts";
import type { ObjRef } from "@agentic-office/types";
import { onStatesOf, opsOf, PAINTS } from "../form/widgets.ts";
import {
  dictOf,
  keyOf,
  newRef,
  pdfDict,
  pdfRef,
  refOf,
  withKey,
  type ObjectChange,
  type ObjectDoc,
} from "../objects/index.ts";
import { builtInFont } from "../notes/printed.ts";
import { drawnValue } from "../projection/index.ts";
import { at, catalogOf } from "../read/index.ts";
import { drawingProblem, drawnRuns } from "./decode.ts";
import { ownFonts } from "./fonts.ts";
import type { FillPlan } from "./plan.ts";
import { lookProblem } from "./states.ts";
import type { FieldWrite } from "./types.ts";

/** The one look a widget's /AP /N gives, or the one it names for `state`. */
function lookOf(doc: ObjectDoc, widget: ObjRef, state: string | null): ObjRef | null {
  const ap = at(doc, pdfRef(widget), "AP");
  if (state === null) return refOf(dictOf(ap)?.get("N") ?? null);
  return refOf(dictOf(at(doc, ap, "N"))?.get(state) ?? null);
}

/** The text a text or choice field's value shows, a list's chosen rows one a line; "" when it holds none. */
function shownText(f: FieldModel): string {
  const v = f.value;
  if (v.v === "text") return drawnValue(v.text, f.format).text;
  if (v.v !== "chosen") return "";
  const rows = v.exports.map((e) => f.choices.find((c) => c.export === e)?.shown ?? e);
  return f.kind === "list" ? rows.join("\n") : (rows[0] ?? "");
}

/** Why a text or choice widget's look does not show `shown` in its own fonts, or null when it does. */
function textProblem(doc: ObjectDoc, f: FieldModel, widget: ObjRef, shown: string): string | null {
  const look = lookOf(doc, widget, null);
  const data = look === null ? null : doc.decoded(look);
  if (look === null || !(data instanceof Uint8Array)) return "it has no look of its own";
  const problem = lookProblem(doc, look);
  if (problem !== null) return `its look ${problem}`;
  const runs = drawnRuns(data, ownFonts(doc, look));
  if (f.kind !== "list") return drawingProblem(runs, shown, null);
  const missing = shown.split("\n").find((row) => row !== "" && !runs.some((r) => r.text === row));
  return missing === undefined ? null : `its look does not draw ${JSON.stringify(missing)}`;
}

/** Why a widget the save does not draw shows something only where a viewer draws it, or null when its look does. */
function leftToViewer(doc: ObjectDoc, f: FieldModel, w: WidgetModel): string | null {
  switch (f.kind) {
    case "signature":
      return null;
    case "checkbox":
    case "radio": {
      const as = at(doc, pdfRef(w.ref), "AS");
      const state = as?.t === "name" ? as.v : "Off";
      if (state === "Off") return null;
      const look = lookOf(doc, w.ref, state);
      return look === null ? `it has no look for /${state}` : lookProblem(doc, look);
    }
    case "push_button": {
      const caption = at(doc, at(doc, pdfRef(w.ref), "MK"), "CA");
      if (caption?.t !== "str" || caption.v.length === 0) return null;
      const look = lookOf(doc, w.ref, null);
      const data = look === null ? null : doc.decoded(look);
      return data instanceof Uint8Array && PAINTS.test(opsOf(data)) ? null : "its caption";
    }
    default: {
      const shown = shownText(f);
      if (shown === "" && (f.kind !== "list" || f.choices.length === 0)) return null;
      return textProblem(doc, f, w.ref, shown);
    }
  }
}

/** True when the save leaves a widget of a field it writes shown by its own look: one it drew, or a state's look. */
function shownBySave(
  doc: ObjectDoc,
  w: FieldWrite,
  widget: ObjRef,
  drawn: ReadonlySet<ObjRef>,
): boolean {
  if (w.stored.k !== "state") return drawn.has(widget);
  const set = w.stored.state.slice(1);
  if (set === "Off" || !onStatesOf(doc, widget).includes(set)) return true;
  // A look of the state set that draws no mark by itself is mended with it (states.ts selfDrawn).
  const look = lookOf(doc, widget, set);
  return look !== null && doc.get(look)?.t === "stream";
}

/** The /AcroForm without /NeedAppearances, in its own object or in the catalog that holds it directly. */
function keyOut(doc: ObjectDoc): ObjectChange[] {
  const root = refOf(keyOf(doc.trailer, "Root"));
  const catalog = root === null ? null : doc.get(root);
  if (root === null || catalog === null) return [];
  const raw = keyOf(catalog, "AcroForm");
  const own = refOf(raw);
  const form = dictOf(own === null ? raw : doc.get(own));
  if (form === null || !form.has("NeedAppearances")) return [];
  const value = pdfDict([...form].filter(([k]) => k !== "NeedAppearances"));
  const why = "need_appearances_out" as const;
  return own === null
    ? [{ ref: root, value: withKey(catalog, "AcroForm", value), why }]
    : [{ ref: own, value, why }];
}

/** The form's font list given /ZaDb, the new object `fresh`, where it is an object of its own without that name. */
function zaDbIn(doc: ObjectDoc, fresh: ObjRef): ObjectChange[] {
  const ref = refOf(keyOf(at(doc, at(doc, catalogOf(doc), "AcroForm"), "DR"), "Font"));
  const list = ref === null ? null : doc.get(ref);
  const fonts = dictOf(list);
  if (ref === null || list === null || fonts === null || fonts.has("ZaDb")) return [];
  const why = "tick_font_in" as const;
  // ZapfDingbats, one of the standard 14 fonts (ISO 32000-1 9.6.2.2).
  return [
    { ref: "new", value: builtInFont("ZapfDingbats"), why },
    { ref, value: withKey(list, "ZaDb", pdfRef(fresh)), why },
  ];
}

/**
 * What a save that writes fields changes for a viewer that draws them itself (/NeedAppearances), or nothing: the key
 * out where every field then shows by its own look, else /ZaDb in a font list of its own where the save ticks a box.
 * `may` is false on a form a signature covers or an XFA layer draws; `drawn` holds each widget the save drew a normal
 * look for; `fresh`, how many new objects the save's other changes add before these.
 */
export function forDrawingViewers(
  doc: ObjectDoc,
  plan: FillPlan,
  form: { readonly fields: readonly FieldModel[]; readonly needAppearances: boolean } | null,
  c: { readonly may: boolean; readonly drawn: ReadonlySet<ObjRef>; readonly fresh: number },
): ObjectChange[] {
  if (!c.may || form === null || !form.needAppearances || plan.writes.size === 0) return [];
  const writes = new Map([...plan.writes.values()].map((w) => [w.field.anchor, w]));
  const left = form.fields.some((f) => {
    const w = writes.get(f.anchor);
    return f.widgets.some((widget) =>
      w === undefined
        ? leftToViewer(doc, f, widget) !== null
        : !shownBySave(doc, w, widget.ref, c.drawn),
    );
  });
  if (!left) return keyOut(doc);
  const ticks = [...writes.values()].some(
    (w) => w.stored.k === "state" && w.stored.state !== "/Off",
  );
  return ticks ? zaDbIn(doc, newRef(doc, c.fresh)) : [];
}
