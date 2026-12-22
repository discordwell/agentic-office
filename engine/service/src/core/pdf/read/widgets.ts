// Where each field's widgets sit and whether a person can see them: a widget hidden by its flags, with no area, or off
// its page's crop box. A field none of whose widgets shows is a hidden field.
import type { PdfHiddenFact } from "@agentic-office/contracts";
import type { AnchorId, ObjRef } from "@agentic-office/types";
import type { ObjectDoc } from "../objects/index.ts";
import type { PdfAnchors, TerminalField } from "./model.ts";
import { HIDDEN_FLAGS, type AnnotRef } from "./notes.ts";
import { boxOf, toDisplay, displaySize, type PageNode } from "./pages.ts";
import { at, numAt } from "./values.ts";

export type WidgetVisibility = "yes" | "hidden_flag" | "no_area" | "off_page";

export function widgetVisibility(
  doc: ObjectDoc,
  widget: ObjRef,
  page: PageNode | undefined,
): WidgetVisibility {
  const v = { t: "ref", v: widget } as const;
  if (((numAt(doc, v, "F") ?? 0) & HIDDEN_FLAGS) !== 0) return "hidden_flag";
  const box = boxOf(doc, at(doc, v, "Rect"));
  if (box === null || box[2] - box[0] < 0.5 || box[3] - box[1] < 0.5) return "no_area";
  if (page === undefined) return "off_page";
  const r = toDisplay(page, box);
  const { w, h } = displaySize(page);
  return r.x1 <= 0 || r.x0 >= w || r.bottom <= 0 || r.top >= h ? "off_page" : "yes";
}

export interface WidgetPlaces {
  /** The fields whose widgets sit on each page, by 0-based page. */
  readonly byPage: readonly AnchorId[][];
  readonly hidden: PdfHiddenFact[];
}

export function placeWidgets(
  doc: ObjectDoc,
  pages: readonly PageNode[],
  fields: readonly TerminalField[],
  annots: readonly AnnotRef[],
  anchors: PdfAnchors,
): WidgetPlaces {
  const pageOf = new Map(annots.map((a) => [a.ref, a.page]));
  const byPage: AnchorId[][] = pages.map(() => []);
  const hidden: PdfHiddenFact[] = [];
  for (const f of fields) {
    if (f.widgets.length === 0) continue;
    const anchor = anchors.anchorOf(
      { kind: "field", ref: f.ref },
      { words: f.fullName, before: "" },
    );
    let shown = false;
    for (const w of f.widgets) {
      const index = pageOf.get(w);
      const list = index === undefined ? undefined : byPage[index];
      if (list !== undefined && !list.includes(anchor)) list.push(anchor);
      if (widgetVisibility(doc, w, index === undefined ? undefined : pages[index]) === "yes")
        shown = true;
    }
    // An invisible signature is a signature, which the header names already, not a hidden field.
    if (!shown && f.type !== "Sig") hidden.push({ fact: "hidden_field", field: anchor });
  }
  return { byPage, hidden };
}
