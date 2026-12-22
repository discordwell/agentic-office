// The values a PDF form's fields hold, as words of its pages where each field stands (placing.ts); a box to tick as a sign,
// ticked or not. A Word file has no field to fill for them.
import type { FieldModel, WidgetModel } from "@agentic-office/contracts";
import { drawnValue } from "../../core/pdf/projection/shown.ts";
import type { PageModel, PdfModel, TextLine } from "../../core/pdf/read/index.ts";
import { turnedWords } from "./direction.ts";
import { put, type PageEdit } from "./placing.ts";
import type { FormSaid } from "./types.ts";

/** A box to tick as a person draws it in words. */
const TICKED = "\u2612";
const NOT_TICKED = "\u2610";

const isBox = (f: FieldModel): boolean => f.kind === "checkbox" || f.kind === "radio";
const nameOf = (f: FieldModel): string => (f.label.text === null ? (f.tooltip ?? f.fullName) : turnedWords(f.label.text)).replace(/\s*:$/u, "");

/** The words a field shows in one of its places; null for none, as an empty field or a button. */
function shownIn(f: FieldModel, w: WidgetModel): string | null {
  const v = f.value;
  if (isBox(f)) return v.v === "state" && v.on && (w.onState === null || w.onState === v.state) ? TICKED : NOT_TICKED;
  if (v.v === "text") return v.text.trim() === "" ? null : drawnValue(v.text, f.format).text.trim();
  if (v.v !== "chosen" || v.exports.length === 0) return null;
  return v.exports.map((e) => f.choices.find((c) => c.export === e)?.shown ?? e).join(", ");
}

/** The lines a page's label finder used for a field, in the page's edit as it stands. */
const labelsOf = (page: PageModel, edit: PageEdit, f: FieldModel): Set<TextLine> =>
  new Set(page.labelLines.flatMap((l) => (l.fields.includes(f.anchor) ? (edit.lines[l.line] ?? []) : [])));

/** A PDF's model with its form's values as words of its pages, and what the receipt says of them; null for no form. */
export function withValues(model: PdfModel): { readonly model: PdfModel; readonly form: FormSaid | null } {
  const fields = (model.form?.fields ?? []).filter((f) => f.kind !== "push_button" && f.kind !== "signature");
  if (fields.length === 0) return { model, form: null };
  const edits = model.pages.map((p): PageEdit => ({ lines: [...p.lines], blocks: [...p.blocks] }));
  const unplaced: { name: string; value: string; page: number }[] = [];
  const words: { page: number; text: string }[] = [];
  let [values, boxes] = [0, 0];
  for (const f of fields)
    for (const w of f.widgets) {
      const text = shownIn(f, w);
      const n = model.pages.findIndex((p) => p.key === w.page);
      const [page, edit] = [model.pages[n], edits[n]];
      if (text === null || (text === NOT_TICKED && w.visible !== "yes")) continue;
      const placed =
        page !== undefined && edit !== undefined && w.visible === "yes" && page.text !== "scanned" &&
        put(edit, { rect: w.rect, tick: isBox(f), loose: false }, text, labelsOf(page, edit, f));
      if (placed) words.push({ page: n + 1, text });
      if (!placed) unplaced.push({ name: nameOf(f), value: text === TICKED ? "ticked" : text, page: n + 1 });
      else if (isBox(f)) boxes += 1;
      else values += 1;
    }
  const empty = fields.filter((f) => !isBox(f) && f.widgets.every((w) => shownIn(f, w) === null)).map(nameOf);
  const pages = model.pages.map((p, k) => ({ ...p, ...edits[k] }));
  return { model: { ...model, pages }, form: { values, boxes, words, empty, unplaced } };
}
