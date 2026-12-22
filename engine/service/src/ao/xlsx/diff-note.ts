// A note line of a sheet's file against its layout. A note of a new row, under a `+ |` line or an insert line, is that
// row's: its edit carries `under`, and send writes it once the insert has made the row.
import { problem, type Ctx } from "./diff-ctx.ts";
import type { Under } from "./edits.ts";
import type { Parsed } from "./parse.ts";
import { cellKey, noteKey } from "./sheet.ts";
import { unescaped } from "./text.ts";

export type Note = Extract<Parsed, { kind: "note" }>;

/** A new row's note: the insert that adds the row, and the cell by its new number. */
interface NewNote {
  readonly under: Under;
  readonly at: string;
}

export function onNote(c: Ctx, p: Note, place?: NewNote): void {
  const e = place === undefined ? c.base.entries.get(noteKey(p.row, p.col)) : undefined;
  const had = e?.kind === "note" ? e : null;
  const before = had?.text ?? null;
  const at = place?.at ?? cellKey(p.row, p.col);
  const by = p.author?.trim() ?? "";
  const keeps =
    had !== null && by !== "" && by !== had.author.trim()
      ? `a note keeps the name of who wrote it (${had.author}): to sign it anew, remove its line, save, and add it again`
      : null;
  if (before !== null && before.trim() === p.text) {
    if (keeps !== null) problem(c, p, `note on ${at} by ${by}`, keeps);
    return;
  }
  const from = { file: c.path, lines: [p.line], before: before ?? "", after: p.text };
  if (p.text === "")
    return problem(c, p, `note on ${at}`, "a note needs its text: remove its line to delete it");
  if (keeps !== null) c.notes.push(`note on ${at} by ${by}: ${keeps}`);
  c.edits.push({
    kind: "note",
    sheet: c.sheet,
    at,
    text: unescaped(p.text),
    expect: before === null ? null : unescaped(before),
    ...(had !== null || by === "" ? {} : { author: by }),
    from,
    ...(place === undefined ? {} : { under: place.under }),
  });
}
