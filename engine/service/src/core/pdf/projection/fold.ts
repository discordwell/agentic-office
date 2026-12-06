// fb's fold: the lines the label finder used, the page's section titles and the words printed by a radio's buttons
// become the page's one form area, since the form view prints them. A line folds only when every word of it is
// printed there: in the label of a field it labels, the choices of a radio on its band, or a section title of its
// page. A block's other lines stay under its own anchor, so fb prints every word plain does.
import type { FieldModel } from "@agentic-office/contracts";
import type { AnchorId, Rect } from "@agentic-office/types";
import { wordsOf } from "../form/index.ts";
import type { PageModel, PdfModel, TextBlock, TextLine } from "../read/index.ts";
import { isBox } from "./shown.ts";

export interface PageFold {
  /** The folded lines, by index into the page's lines, each with the fields whose printed label it is. */
  readonly lines: ReadonlyMap<number, readonly AnchorId[]>;
  readonly titles: readonly string[];
  /** What the form area's box spans: its folded lines and the page's visible widgets. */
  readonly rects: readonly Rect[];
}

const onBand = (l: TextLine, r: Rect): boolean => r.top < l.rect.bottom && l.rect.top < r.bottom;

/** The words fb prints for a field in its form line: its label and the hint printed in its box. */
const printedWords = (f: FieldModel | undefined): string[] =>
  f === undefined ? [] : [f.label.text ?? "", f.label.hint ?? ""].flatMap(wordsOf);

function lineFolds(
  l: TextLine,
  labels: readonly AnchorId[],
  page: PageModel,
  form: { byAnchor: ReadonlyMap<AnchorId, FieldModel>; radios: readonly FieldModel[] },
  titleWords: ReadonlySet<string>,
): boolean {
  const radios = form.radios.filter((f) =>
    f.widgets.some((w) => w.page === page.key && onBand(l, w.rect)),
  );
  if (labels.length === 0 && radios.length === 0) return false;
  const cover = new Set([
    ...titleWords,
    ...labels.flatMap((a) => printedWords(form.byAnchor.get(a))),
    ...radios.flatMap((f) => f.choices.flatMap((c) => wordsOf(c.shown))),
  ]);
  const words = wordsOf(l.text);
  return words.length > 0 && words.every((w) => cover.has(w));
}

/** fb's fold of page `index` (0-based); a page with no widget folds nothing. */
export function foldOf(model: PdfModel, index: number): PageFold {
  const page = model.pages[index];
  if (page === undefined || page.formArea === null)
    return { lines: new Map(), titles: [], rects: [] };
  const fields = model.form?.fields ?? [];
  const titles = [
    ...new Set(
      (model.form?.sections ?? []).filter((s) => s.page === index + 1).map((s) => s.title),
    ),
  ];
  const titleWords = new Set(titles.flatMap(wordsOf));
  const form = {
    byAnchor: new Map(fields.map((f) => [f.anchor, f])),
    radios: fields.filter((f) => f.kind === "radio" && !isBox(f)),
  };
  const labelled = new Map(page.labelLines.map((l) => [l.line, l.fields]));
  const lines = new Map<number, readonly AnchorId[]>();
  for (const b of page.blocks)
    for (const i of b.lines) {
      const l = page.lines[i];
      const labels = labelled.get(i) ?? [];
      if (
        l !== undefined &&
        (titles.includes(b.text) || lineFolds(l, labels, page, form, titleWords))
      )
        lines.set(i, labels);
    }
  const widgets = fields.flatMap((f) =>
    f.widgets.filter((w) => w.page === page.key && w.visible === "yes").map((w) => w.rect),
  );
  const folded = [...lines.keys()].flatMap((i) => page.lines[i]?.rect ?? []);
  return { lines, titles, rects: [...folded, ...widgets] };
}

/** A block's lines that fb prints under the block's anchor, in order. */
export const keptLines = (b: TextBlock, fold: PageFold): number[] =>
  b.lines.filter((i) => !fold.lines.has(i));
