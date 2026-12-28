// What the form fields of a document take, for the folder's guide: each date field's format and each drop-down's list,
// by the name a person reads the field by.
import { formPlaces, TOKENS } from "@agentic-office/contracts/marks";
import { keptInPlace, keptWith } from "../kept.ts";
import type { DocView, ViewBlock, ViewText } from "../projection/model.ts";
import { fillablesIn } from "./fill-place.ts";
import { wordsOf } from "./words.ts";

/** A date field: its name, and the format it shows its date in. */
export interface DateForm {
  readonly name: string;
  readonly format: string;
}

/** A field with a list: its name and the entries; `other`, one that takes other words too, as a combo box does. */
export interface ListForm {
  readonly name: string;
  readonly entries: readonly string[];
  readonly other: boolean;
}

export interface FormFacts {
  readonly dates: readonly DateForm[];
  readonly lists: readonly ListForm[];
}

/** The most words of a line a field without a name of its own goes by. */
const LABEL = 5;

const textOf = (b: ViewBlock | undefined): string => (b?.body.k === "text" ? b.body.text : "");
const cellOf = (b: ViewBlock | undefined): ViewText["cell"] => (b?.body.k === "text" ? b.body.cell : null);
/** The words of a text before a field, back to the field or box before it, without the marks that end a label. */
export const wordsBefore = (text: string): string[] =>
  text
    .replaceAll(TOKENS, "|")
    .replace(/^.*\|/su, "")
    .replace(/[\s:.·…_⇥↵]+$/u, "")
    .split(/[\s⇥↵]+/u)
    .filter((x) => x !== "");
const lastWords = (text: string): string => wordsBefore(text).slice(-LABEL).join(" ");

type FormPiece = ReturnType<typeof fillablesIn>[number];

/** What a field takes: the format of a date, or a list. */
function takes(p: FormPiece): Omit<DateForm, "name"> | Omit<ListForm, "name"> | null {
  if (p.k === "field") {
    const { form } = p;
    if (form?.k === "list") return { entries: form.entries, other: false };
    return form?.type === "date" && form.format !== null ? { format: form.format } : null;
  }
  const { kind, date, items, bound, property, placeholder } = p.props;
  if (bound && property === null) return null;
  if (date !== null) return date.format === null ? null : { format: date.format };
  if (kind !== "drop_down" && kind !== "combo_box") return null;
  // The prompt itself stands in the list Word starts a control with, and is no choice.
  const prompt = placeholder ? wordsOf(p.children) : null;
  const entries = items.map((i) => i.display).filter((x) => x !== prompt && x !== "");
  return { entries, other: kind === "combo_box" };
}

/** The text block before block `i`: in its own cell or an earlier one of its row, or in the same run of paragraphs. */
function beside(blocks: readonly ViewBlock[], i: number): ViewBlock | undefined {
  const cell = cellOf(blocks[i]);
  if (cell === null) return cellOf(blocks[i - 1]) === null ? blocks[i - 1] : undefined;
  const prev = blocks.slice(0, i).findLast((b) => cellOf(b) !== null);
  const at = cellOf(prev);
  return at?.table === cell.table && at.row === cell.row ? prev : undefined;
}

/** The text of the cell before block `b`'s in its row, or of the paragraph before it. */
export const textBeside = (blocks: readonly ViewBlock[], b: ViewBlock): string =>
  textOf(beside(blocks, blocks.indexOf(b)));

const factsBy = keptWith<FormFacts>();
/** What the date fields and the lists of a document take, in order. */
export const formFacts = (view: DocView): FormFacts => factsBy(view, [], () => factsIn(view.stories.flatMap((s) => s.blocks)));

/** The places of the blocks that hold a field which takes a date or a list. */
const formsBy = keptInPlace<readonly number[]>();
const holdsForm = (b: ViewBlock): boolean =>
  b.source.k === "p" && b.body.k === "text" && fillablesIn(b.source.para.pieces).some((p) => takes(p) !== null);

function factsIn(blocks: readonly ViewBlock[]): FormFacts {
  const dates: DateForm[] = [];
  const lists: ListForm[] = [];
  for (const i of [...formsBy(blocks, [], [], (from, to) => blocks.slice(from, to).flatMap((b, k) => (holdsForm(b) ? [from + k] : [])))].flat()) {
    const b = blocks[i];
    if (b?.source.k !== "p" || b.body.k !== "text") continue;
    const places = formPlaces(b.body.text);
    fillablesIn(b.source.para.pieces).forEach((p, k) => {
      const what = takes(p);
      if (what === null) return;
      const own = p.k === "control" ? (p.props.title ?? p.props.tag) : null;
      const names = [
        own ?? "",
        lastWords(textOf(b).slice(0, places[k]?.at ?? 0)),
        lastWords(textOf(beside(blocks, i))),
        wordsOf(p.k === "field" ? p.result : p.children),
      ];
      const name = names.find((x) => x !== "") ?? "";
      if ("format" in what) dates.push({ name, ...what });
      else lists.push({ name, ...what });
    });
  }
  return { dates, lists };
}
