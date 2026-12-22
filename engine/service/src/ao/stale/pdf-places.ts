// The places of a PDF's words, read from its folder: each field of its form under its label, and the notes ao
// wrote.
import type { Place } from "./places.ts";

export interface PdfWords {
  readonly fields: readonly { readonly anchor: string; readonly name: string; readonly value: string }[];
  readonly notes: readonly { readonly anchor: string; readonly text: string; readonly mine: boolean }[];
  /** The folder's files, by path. */
  readonly files: Readonly<Record<string, string>>;
}

const lineOf = (text: string, anchor: string): number => text.split("\n").findIndex((l) => l.includes(`{${anchor}}`)) + 1;

export function pdfPlaces({ fields, notes, files }: PdfWords): Place[] {
  const [form = "", noted = ""] = [files["fields.md"], files["notes.md"]];
  return [
    ...fields.flatMap(({ anchor, name, value }): Place[] =>
      value === "" ? [] : [{ id: anchor, at: `fields.md line ${lineOf(form, anchor)}`, text: value, kind: "line", label: name }],
    ),
    ...notes.flatMap(({ anchor, text, mine }): Place[] =>
      mine ? [{ id: anchor, at: `notes.md line ${lineOf(noted, anchor)}`, text, kind: "aside" }] : [],
    ),
  ];
}
