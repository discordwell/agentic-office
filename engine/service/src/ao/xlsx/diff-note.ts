// A note line of a sheet's file against its layout. A note under a `+ |` line is that new row's: its edit carries
// `under`, and send writes it once the insert has made the row.
import { problem, type Ctx } from "./diff-ctx.ts";
import type { SheetEdit } from "./edits.ts";
import type { Parsed } from "./parse.ts";
import { cellKey, noteKey } from "./sheet.ts";
import { unescaped } from "./text.ts";

export type Note = Extract<Parsed, { kind: "note" }>;
type Under = NonNullable<Extract<SheetEdit, { kind: "note" }>["under"]>;

export function onNote(c: Ctx, p: Note, under?: Under): void {
  const e = under === undefined ? c.base.entries.get(noteKey(p.row, p.col)) : undefined;
  const before = e?.kind === "note" ? e.text : null;
  const at = cellKey(under === undefined ? p.row : under.after + under.k, p.col);
  if (before !== null && before.trim() === p.text) {
    if (e?.kind === "note" && p.author !== null && p.author !== e.author)
      problem(
        c,
        p,
        `note on ${at} by ${p.author}`,
        `a note keeps the name of who wrote it (${e.author}): to sign it anew, remove its line, save, and add it again`,
      );
    return;
  }
  const from = { file: c.path, lines: [p.line], before: before ?? "", after: p.text };
  if (p.text === "")
    return problem(c, p, `note on ${at}`, "a note needs its text: remove its line to delete it");
  c.edits.push({
    kind: "note",
    sheet: c.sheet,
    at,
    text: unescaped(p.text),
    expect: before === null ? null : unescaped(before),
    from,
    ...(under === undefined ? {} : { under }),
  });
}
