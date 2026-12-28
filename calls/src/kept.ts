// The signature over a file, which any change breaks, and its macros, which none touches: what they name of a workbook
// by a sheet's name or a cell's address stays as it was, whatever moves.
import type { OpenDocument } from "@agentic-office/contracts";
import { packageParts, relationshipsOf } from "@agentic-office/service/core";
import type { PartName } from "@agentic-office/types";
import type { BookChange, BookMoved } from "./book/types.ts";
import type { Note } from "./types.ts";

const SIGNED = /\/digital-signature\/origin$/u;
export const isSigned = (doc: OpenDocument): boolean => relationshipsOf(doc, null).some((r) => SIGNED.test(r.type));

/** For an answer whose file is `doc` with changes; `name`: what the caller calls that file. */
export const signatureNotes = (doc: OpenDocument, name = "The file"): Note[] =>
  isSigned(doc) ? [{ code: "signature_broken", line: null, said: `${name} was signed, and its signature does not hold for the file with these changes.` }] : [];

const macrosOf = (doc: OpenDocument): PartName | null => packageParts(doc).find((p) => /\/vbaProject\.bin$/iu.test(p.name))?.name ?? null;
export const holdsMacros = (doc: OpenDocument): boolean => macrosOf(doc) !== null;

const MACROS_SIGNED = /\/vbaProjectSignature(?:Agile|V3)?$/u;
const named = (sheets: readonly string[]): string => [...new Set(sheets)].map((s) => `"${s}"`).join(", ");

/** What the macros of the workbook `doc` do not follow. */
export function macroNotes(doc: OpenDocument, changes: readonly BookChange[], moved: readonly BookMoved[]): Note[] {
  const macros = macrosOf(doc);
  if (macros === null) return [];
  const note = (code: string, said: string): Note => ({ code, line: null, said });
  const gone = named(moved.flatMap((m) => (m.axis === "sheet" ? [m.sheet] : [])));
  const shifted = named(moved.flatMap((m) => (m.axis === "sheet" ? [] : [m.sheet])));
  const others = changes.some((c) => c.part === "sheets" && (c.kind === "added" || c.kind === "removed"));
  const signed = relationshipsOf(doc, macros).some((r) => MACROS_SIGNED.test(r.type));
  return [
    ...(gone === "" ? [] : [note("macros_stay", `The macros are as they were: one that names ${gone} finds no such sheet now.`)]),
    ...(shifted === "" ? [] : [note("macros_stay", `The macros are as they were: one that names cells of ${shifted} by address gets those that stand there now.`)]),
    ...(signed && others
      ? [note("macros_signed", "The macros are signed. Excel keeps a part of them for each sheet, so it takes the signature off when it next saves the file.")]
      : []),
  ];
}
