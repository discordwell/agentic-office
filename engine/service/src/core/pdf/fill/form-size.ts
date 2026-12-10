// The size a value starts from: the one the form itself sets its box (read/form-sizes.ts), not one an earlier save of
// ours stored in the box's /DA to fit the value it drew then. Without it a corrected value drew at the smaller size
// an earlier value needed, in a box the form sets at 9.5 pt.
import type { FieldModel, WidgetModel } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import type { PdfModel } from "../read/index.ts";

/** The model with each widget of the text fields `written` at the size the form itself sets it. */
export function formSized(model: PdfModel, written: ReadonlySet<AnchorId>): PdfModel {
  const form = model.form;
  if (form === null) return model;
  const sized = (w: WidgetModel): WidgetModel => {
    const size = model.formSizes.get(w.ref);
    return size === undefined || size === w.look.size ? w : { ...w, look: { ...w.look, size } };
  };
  const fields = form.fields.map((f): FieldModel =>
    f.kind === "text" && written.has(f.anchor) ? { ...f, widgets: f.widgets.map(sized) } : f,
  );
  return { ...model, form: { ...form, fields } };
}
