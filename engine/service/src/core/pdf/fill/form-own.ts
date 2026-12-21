// What a value starts from: the size, box and flags the form itself sets (read/form-own.ts), not those an earlier save
// of ours stored to fit the value it drew then. Without it a corrected value drew at the smaller size an earlier value
// needed, and a one-line box once set to wrap wrapped for good. A signed form keeps its boxes and flags as they are.
import type { FieldModel, WidgetModel } from "@agentic-office/contracts";
import type { AnchorId } from "@agentic-office/types";
import { MULTILINE, sameBox } from "../objects/index.ts";
import { toDisplay, type PdfModel } from "../read/index.ts";

/** The model with each of the text fields `written` as the form itself sets it. */
export function asFormSets(model: PdfModel, written: ReadonlySet<AnchorId>): PdfModel {
  const form = model.form;
  if (form === null) return model;
  const { sizes, boxes, flags } = model.formOwn;
  const free = model.signatures.length === 0;
  const own = (w: WidgetModel): WidgetModel => {
    const size = sizes.get(w.ref) ?? w.look.size;
    const box = boxes.get(w.ref);
    const page = model.pages.find((p) => p.key === w.page);
    const back =
      !free || box === undefined || page === undefined || sameBox(box, w.box)
        ? {}
        : { box, rect: toDisplay(page, box) };
    return { ...w, ...back, look: size === w.look.size ? w.look : { ...w.look, size } };
  };
  const oneLine = (f: FieldModel): boolean =>
    free && f.flags.multiline && ((flags.get(f.ref)?.all ?? MULTILINE) & MULTILINE) === 0;
  const fields = form.fields.map((f): FieldModel => {
    if (f.kind !== "text" || !written.has(f.anchor)) return f;
    const set = oneLine(f) ? { flags: { ...f.flags, multiline: false } } : {};
    return { ...f, ...set, widgets: f.widgets.map(own) };
  });
  return { ...model, form: { ...form, fields } };
}
