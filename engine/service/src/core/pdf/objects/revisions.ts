// Revisions from the chain: a revision ends at the end of line after the %%EOF that follows a startxref naming one of
// the chain's sections. A linearized file's first-page section, whose trailer is followed by "startxref 0", falls in
// revision 1 with the main section at the file's end, which its /Prev names.
import { Cursor, eofEnd, indexOf, latin1Bytes } from "./syntax.ts";
import type { XrefForm, XrefSection } from "./xref.ts";

export interface RevisionSpan {
  readonly start: number;
  /** The byte after the end of line that follows the %%EOF after the startxref naming the revision's newest section. */
  readonly end: number;
  /** In file order. */
  readonly sections: readonly { readonly at: number; readonly form: XrefForm }[];
}

const STARTXREF = latin1Bytes("startxref");

/** Each startxref's value and the end of its %%EOF line, in file order. */
function markers(bytes: Uint8Array): { readonly names: number; readonly end: number }[] {
  const out: { names: number; end: number }[] = [];
  for (let at = indexOf(bytes, STARTXREF); at >= 0; at = indexOf(bytes, STARTXREF, at + 1)) {
    const c = new Cursor(bytes, at + STARTXREF.length);
    const names = c.integer();
    const end = names === null ? null : eofEnd(bytes, c.at);
    if (names !== null && end !== null) out.push({ names, end });
  }
  return out;
}

/** Where what an offset names starts: one save may name a section by the blanks before it, and another by its first letter. */
function afterBlanks(bytes: Uint8Array, at: number): number {
  let k = at;
  while (k < bytes.length && [0x00, 0x09, 0x0a, 0x0c, 0x0d, 0x20].includes(bytes[k] ?? -1)) k++;
  return k;
}

export function revisionsOf(
  bytes: Uint8Array,
  sections: readonly XrefSection[],
  problems: string[],
): { readonly revisions: RevisionSpan[]; readonly sectionRevision: number[] } {
  // A startxref ends a revision only when every section older than the one it names lies before its %%EOF: a
  // linearized file whose first-page trailer names its own section does not end a revision there.
  const ends = [
    ...new Set(
      markers(bytes)
        .filter((m) => {
          const k = sections.findIndex((s) => afterBlanks(bytes, s.at) === afterBlanks(bytes, m.names));
          return k >= 0 && sections.slice(k + 1).every((s) => s.at < m.end);
        })
        .map((m) => m.end),
    ),
  ].sort((a, b) => a - b);
  const sectionRevision = sections.map((s) => {
    const i = ends.findIndex((end) => end > s.at);
    if (i < 0)
      problems.push(
        `the section at ${s.at} has no startxref and %%EOF after it that names a section`,
      );
    return i < 0 ? Math.max(0, ends.length - 1) : i;
  });
  const revisions = ends.map((end, i) => ({
    start: i === 0 ? 0 : (ends[i - 1] ?? 0),
    end,
    sections: sections
      .filter((_, k) => sectionRevision[k] === i)
      .map((s) => ({ at: s.at, form: s.form }))
      .sort((a, b) => a.at - b.at),
  }));
  revisions.forEach((r, i) => {
    if (r.sections.length === 0) problems.push(`revision ${i + 1} holds no section of the chain`);
  });
  return { revisions, sectionRevision };
}
