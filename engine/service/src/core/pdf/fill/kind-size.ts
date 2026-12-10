// The size a value starts from: the form's other values of its kind, not only its own /DA. A box an earlier save drew
// smaller to fit holds that size in its /DA (objects/da.ts), and the next value written there would start from it,
// however short: a door's DERECHA drawn at 5.4 pt among boxes like it whose values read 7.4 pt. A widget starts from
// the largest fixed size of the text boxes of its kind: the same /DA but for its size (daKind), and the same height.
import type { FieldModel, WidgetModel } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { daKind } from "../objects/index.ts";
import type { PdfModel } from "../read/index.ts";

/** Box heights this close are one kind. */
const SAME_HEIGHT = 0.5;

const heightOf = (w: WidgetModel): number => w.rect.bottom - w.rect.top;
const kindOf = (w: WidgetModel): string | null => daKind(w.look.da ?? "")?.kind ?? null;

/** The model with each widget of the fields `written` raised to the largest fixed size of its kind on the form. */
export function kindSized(model: PdfModel, written: ReadonlySet<AnchorId>): PdfModel {
  const form = model.form;
  if (form === null) return model;
  const boxes = form.fields.filter((f) => f.kind === "text").flatMap((f) => f.widgets);
  const raised = (w: WidgetModel): WidgetModel => {
    const kind = kindOf(w);
    if (kind === null) return w;
    const peers = boxes.filter(
      (o) => kindOf(o) === kind && Math.abs(heightOf(o) - heightOf(w)) <= SAME_HEIGHT,
    );
    const most = Math.max(...peers.map((o) => o.look.size));
    return most > w.look.size ? { ...w, look: { ...w.look, size: most } } : w;
  };
  const sized = (f: FieldModel): FieldModel =>
    f.kind === "text" && written.has(f.anchor) ? { ...f, widgets: f.widgets.map(raised) } : f;
  return { ...model, form: { ...form, fields: form.fields.map(sized) } };
}
