// What the form fields of a document take, for the folder's guide: each date field's format and each drop-down's list,
// by the name a person reads the field by.
import { formPlaces } from "@agentic-office/contracts/marks";
import type { ViewBlock } from "../projection/model.ts";
import type { Piece } from "../wml/index.ts";
import { fillablesIn } from "./fill-place.ts";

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
const TOKENS = /⟦(?:[^⟦⟧]|⟦[^⟦⟧]*⟧)*⟧/gu;

const textOf = (b: ViewBlock | undefined): string => (b?.body.k === "text" ? b.body.text : "");
/** The last words of a text before a field, without the marks that end a label. */
const lastWords = (text: string): string =>
  text
    .replaceAll(TOKENS, "|")
    .replace(/^.*\|/su, "")
    .replace(/[\s:.·…_⇥↵]+$/u, "")
    .split(/[\s⇥↵]+/u)
    .slice(-LABEL)
    .join(" ");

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

/** The block before in the same row of a table, or in the same run of paragraphs: where a field's label may stand. */
function beside(blocks: readonly ViewBlock[], i: number): ViewBlock | undefined {
  const [b, prev] = [blocks[i], blocks[i - 1]];
  const same = (k: number): boolean => prev?.path[k] === b?.path[k];
  const length = b?.path.length ?? 0;
  return prev?.scope === b?.scope && prev?.path.length === length && [...Array(Math.max(0, length - 2)).keys()].every(same)
    ? prev
    : undefined;
}

const wordsOf = (pieces: readonly Piece[]): string =>
  pieces.map((p) => (p.k === "text" ? p.text : "")).join("");

/** What the date fields and the lists of these blocks take, in order. */
export function formFacts(blocks: readonly ViewBlock[]): FormFacts {
  const dates: DateForm[] = [];
  const lists: ListForm[] = [];
  blocks.forEach((b, i) => {
    if (b.source.k !== "p" || b.body.k !== "text") return;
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
  });
  return { dates, lists };
}
