// make, a file of today's kind from one of an older or a neighbouring kind: a program of the caller's writes it, and ao
// counts what stands in both files with readers of its own, as that program's word that it did is no count.
import { formOf, oldHeld, type OldForm } from "@agentic-office/service/ao/from-old";
import { DEFAULT_LIMITS, openPackage } from "@agentic-office/service/core";
import { misfitsFound } from "../check/deck-fits.ts";
import type { Note, Refused } from "../types.ts";
import type { FromOld, MadeFromOld, NewKind } from "./types.ts";

type As = FromOld["as"];
const NEW: Readonly<Record<As, { readonly to: NewKind; readonly kind: "wordprocessing" | "spreadsheet" | "presentation"; readonly said: string }>> = {
  word: { to: "docx", kind: "wordprocessing", said: "a Word file" },
  workbook: { to: "xlsx", kind: "spreadsheet", said: "a workbook" },
  deck: { to: "pptx", kind: "presentation", said: "a deck" },
};
/** What each old form is made into; a page of the web, plain words or a kind that ao does not know may become any. */
const OF: Readonly<Partial<Record<OldForm, As>>> = { doc: "word", rtf: "word", odt: "word", xls: "workbook", ods: "workbook", ppt: "deck", odp: "deck" };

const refused = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });
const note = (code: string, said: string): Note => ({ code, line: null, said });
const opens = (file: Uint8Array, as: As): boolean => openPackage(file, DEFAULT_LIMITS, [NEW[as].kind]).ok;

export async function fromOld({ as, from, convert }: FromOld): Promise<MadeFromOld | Refused> {
  const form = formOf(from);
  const held = oldHeld(form, from);
  if (form === "locked" || held.kind === "locked") return refused("encrypted", "The old file is encrypted: only its password opens it.");
  const given = form === "office" ? (Object.keys(NEW) as As[]).find((k) => opens(from, k)) : OF[form];
  if (given !== undefined && given !== as) return refused("wrong_kind", `The file is ${NEW[given].said}: ask for it with \`as: "${given}"\`.`);
  if (form === "office" && given !== undefined) return { ok: true, format: as, file: from, same: [], apart: [], uncounted: null, notes: [note("made_before", `The file is one of today's kind already, whatever its name says: it is given back as it is.`)] };

  let file: Uint8Array;
  try {
    file = await convert(from, NEW[as].to);
  } catch (error) {
    return refused("not_converted", `The converter made no file: ${error instanceof Error && error.message !== "" ? error.message : typeof error === "string" && error !== "" ? error : "it gave no reason"}`);
  }
  if (!(file instanceof Uint8Array) || !opens(file, as)) return refused("not_converted", `What the converter gave does not open as ${NEW[as].said} (.${NEW[as].to}).`);
  // How the boxes of the old deck stood is not known.
  const wrong = as === "deck" ? misfitsFound(file).map(({ code, line, said }): Note => ({ code, line, said })) : [];
  const compared = held.kind === "read" ? held.against(file) : null;
  if (compared === null) {
    const why = form === "other" || form === "office" ? "ao does not read files of its kind" : held.kind === "unread" ? held.why : "the new file does not read";
    return { ok: true, format: as, file, same: [], apart: [], uncounted: `What the old file holds is not counted, as ${why}: compare the two by eye.`, notes: wrong };
  }
  const { same, apart, left, unseen } = compared;
  return { ok: true, format: as, file, same, apart, uncounted: null, notes: [...left.map((said) => note("stays_in_the_old_file", said)), note("not_compared", `Not compared: ${unseen}.`), ...wrong] };
}
