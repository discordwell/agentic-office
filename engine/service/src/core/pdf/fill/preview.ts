// The several-line fields an earlier save of ours drew that Preview still draws wrong. PDFKit lays /V out itself from
// the box's top at /DA's size, whatever the appearance draws, so a value drawn clear of a rule or of the words printed
// in its box can run over them there, and a size an earlier version of ours took to show it whole can cut it. A later
// save that writes only other fields still names them.
import type { AnchorId } from "@agentic-office/types";
import { writtenByUs } from "../notes/history.ts";
import { frame } from "./appearance.ts";
import { drawFont } from "./fonts.ts";
import { pdfkitOver, pdfkitShows, pdfkitSize, startsLower } from "./layout.ts";
import { printIn, rulesIn } from "./obstacles.ts";
import type { FieldWrite, FillBase } from "./types.ts";

/** What Preview cuts of a value laid out at whole size `s`, in the receipt's words, or null when it shows it all. */
function cutWords(shown: string, cut: string, s: number): string | null {
  if (cut === "") return null;
  if (shown === "")
    return `Preview draws it at ${s} pt in a box too low for a line, so ${JSON.stringify(cut)} is cut through the middle or not drawn at all`;
  return `Preview draws it at ${s} pt and shows ${JSON.stringify(shown)}, not ${JSON.stringify(cut)}`;
}

/** Of the fields of ours the update does not write, those Preview runs over a rule or printed words, or cuts. */
export function earlierInPreview(
  base: FillBase,
  writes: ReadonlyMap<AnchorId, FieldWrite>,
): {
  readonly overRules: AnchorId[];
  readonly underPrint: AnchorId[];
  readonly cut: { readonly anchor: AnchorId; readonly what: string }[];
} {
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
  const cut = new Map<AnchorId, string>();
  for (const { field, text } of texts.filter((t) => ours.has(t.field.ref))) {
    for (const w of field.widgets) {
      const font = drawFont(doc, w.look.fontName);
      if (font === null) continue;
      const { box } = frame(w);
      const size = { size: w.look.size, store: false };
      if (pdfkitOver(font, box, text, w.look.size, size, rulesIn(model, w)).length > 0)
        overRules.add(field.anchor);
      if (printIn(model, w).length > 0 && !startsLower(text)) underPrint.add(field.anchor);
      const s = pdfkitSize(w.look.size);
      const shows = pdfkitShows(font, box, text, s, true);
      const what = cutWords(shows.shown, shows.cut, s);
      if (what !== null && !cut.has(field.anchor)) cut.set(field.anchor, what);
    }
  }
  return {
    overRules: [...overRules],
    underPrint: [...underPrint],
    cut: [...cut].map(([anchor, what]) => ({ anchor, what })),
  };
}
