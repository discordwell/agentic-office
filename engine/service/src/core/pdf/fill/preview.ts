// The several-line fields an earlier save of ours drew that Preview still draws over what their boxes print. PDFKit
// lays /V out itself from the box's top, whatever the appearance draws, so a value drawn clear of a rule or of the
// words printed in its box can run over them there. A later save that writes only other fields still names them.
import type { AnchorId } from "@agentic-office/types";
import { writtenByUs } from "../notes/history.ts";
import { drawFont } from "./fonts.ts";
import { pdfkitOver, startsLower } from "./layout.ts";
import { printIn, rulesIn } from "./obstacles.ts";
import type { FieldWrite, FillBase } from "./types.ts";

/** Of the fields of ours the update does not write, those whose value Preview runs over a rule or printed words. */
export function earlierOver(
  base: FillBase,
  writes: ReadonlyMap<AnchorId, FieldWrite>,
): { readonly overRules: AnchorId[]; readonly underPrint: AnchorId[] } {
  const { doc, model } = base;
  const texts = (model.form?.fields ?? []).flatMap((f) =>
    f.flags.multiline && f.value.v === "text" && f.value.text !== "" && !writes.has(f.anchor)
      ? [{ field: f, text: f.value.text }]
      : [],
  );
  const ours = new Set(
    writtenByUs(
      doc,
      texts.map((t) => t.field.ref),
    ),
  );
  const overRules = new Set<AnchorId>();
  const underPrint = new Set<AnchorId>();
  for (const { field, text } of texts.filter((t) => ours.has(t.field.ref))) {
    for (const w of field.widgets) {
      const font = drawFont(doc, w.look.fontName);
      if (font === null) continue;
      const [x0, y0, x1, y1] = w.box;
      const box = { w: Math.abs(x1 - x0), h: Math.abs(y1 - y0) };
      const size = { size: w.look.size, store: false };
      if (pdfkitOver(font, box, text, w.look.size, size, rulesIn(model, w)).length > 0)
        overRules.add(field.anchor);
      if (printIn(model, w).length > 0 && !startsLower(text)) underPrint.add(field.anchor);
    }
  }
  return { overRules: [...overRules], underPrint: [...underPrint] };
}
