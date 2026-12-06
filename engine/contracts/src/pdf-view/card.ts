// The card under the reply for a PDF: computed from the base and the draft, never from the claim. fb names each field
// by its printed label, plain by its full name, as every other PDF result does.
import type { NotDone } from "../change-card.ts";
import type { PdfCard } from "../pdf/card.ts";
import type { PdfViewSwitches } from "../pdf/projection.ts";
import { fieldName, plural } from "./words.ts";

/** A computed field carries no full name on the card: plain names it by its anchor. */
const byAnchor = (
  f: { readonly anchor: string; readonly label: string | null },
  arm: PdfViewSwitches,
): string => (arm.view === "plain" || f.label === null ? `{${f.anchor}}` : `"${f.label}"`);

const boxCount = (n: number, done: string): string[] =>
  n === 0 ? [] : [`${plural(n, "box", "boxes")} ${done}`];

function headLine(c: PdfCard): string {
  const kept = c.signatures.filter((s) => s.state === "kept").length;
  const copy = c.signatures.some((s) => s.state === "not_in_copy");
  const ticked = c.ticked.filter((t) => t.checked).length;
  const parts = [
    ...(c.filled.length === 0 ? [] : [`${plural(c.filled.length, "field")} filled`]),
    ...boxCount(ticked, "ticked"),
    ...boxCount(c.ticked.length - ticked, "unticked"),
    ...(c.computed.length === 0 ? [] : [`${plural(c.computed.length, "total")} recomputed`]),
    ...(c.notes.length === 0 ? [] : [plural(c.notes.length, "note change")]),
    ...(c.pages.length === 0 ? [] : [plural(c.pages.length, "page change")]),
    ...(c.marksWaiting === 0
      ? []
      : [`${plural(c.marksWaiting, "redaction box", "redaction boxes")} waiting for review`]),
    ...(c.revisionsAdded === 0 ? [] : [plural(c.revisionsAdded, "revision") + " added"]),
    ...(kept === 0 ? [] : [kept === 1 ? "signature kept" : `${kept} signatures kept`]),
    ...(copy ? ["the copy is unsigned"] : []),
  ];
  return [c.doc, ...(parts.length === 0 ? ["no change"] : parts)].join(" · ");
}

export function renderPdfCard(
  c: PdfCard,
  arm: PdfViewSwitches,
  notDoneText: (n: NotDone) => string,
): string {
  const filled = c.filled.map((f) => `${fieldName(f, arm)} ${f.after}`);
  const boxes = (checked: boolean, word: string): string[] => {
    const names = c.ticked.filter((t) => t.checked === checked).map((t) => fieldName(t, arm));
    return names.length === 0 ? [] : [`${word}: ${names.join(", ")}`];
  };
  const ticks = [...boxes(true, "Ticked"), ...boxes(false, "Unticked")];
  const computed = c.computed.map((f) => `${byAnchor(f, arm)} ${f.after}`);
  const notComputed = c.notComputed.map((f) => `${byAnchor(f, arm)} (${f.why})`);
  const counted = [
    ...(computed.length === 0 ? [] : [`Computed: ${computed.join(", ")}`]),
    ...(notComputed.length === 0 ? [] : [`Not computed: ${notComputed.join(", ")}`]),
  ];
  const shown = c.shownBy;
  return [
    headLine(c),
    ...(filled.length === 0 ? [] : [`Filled: ${filled.join(", ")}`]),
    ...(ticks.length === 0 ? [] : [ticks.join(" · ")]),
    ...(counted.length === 0 ? [] : [counted.join(" · ")]),
    ...(c.notes.length === 0 ? [] : [`Notes: ${c.notes.join("; ")}`]),
    ...(c.pages.length === 0 ? [] : [`Pages: ${c.pages.join("; ")}`]),
    ...(c.secondLayer === "none" && shown.of === 0
      ? []
      : [
          [
            ...(c.secondLayer === "none" ? [] : ["Second layer (XFA): in step"]),
            ...(shown.of === 0
              ? []
              : [
                  `Shown by PDFium and PDF.js: ${Math.min(shown.pdfium, shown.pdfjs)} of ${shown.of}`,
                ]),
          ].join(" · "),
        ]),
    ...(c.notDone.length === 0
      ? []
      : [
          `Not done: ${plural(c.notDone.length, "change")} the agent tried did not land: ${c.notDone.map(notDoneText).join("; ")}.`,
        ]),
    ...(c.notChecked.length === 0 ? [] : [`Not checked: ${c.notChecked.join("; ")}`]),
  ].join("\n");
}
