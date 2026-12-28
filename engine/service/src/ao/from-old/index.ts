// @agentic-office/service/ao/from-old: what stands in a file of an older or a neighbouring form, counted beside the
// file of today's form made from it.
import type { OpenDocument } from "@agentic-office/contracts";
import { DEFAULT_LIMITS, openPackage, partXml, type PackageKind } from "../../core/opc/index.ts";
import { bookCompared } from "./book-said.ts";
import type { BookStands } from "./book-types.ts";
import { deckCompared } from "./deck-said.ts";
import type { DeckStands } from "./deck-types.ts";
import { docStands } from "./doc.ts";
import { docxStands } from "./docx.ts";
import type { OldForm } from "./form.ts";
import { odpStands } from "./odp.ts";
import { odsStands } from "./ods.ts";
import { odtStands } from "./odt.ts";
import { pptStands } from "./ppt.ts";
import { pptxStands } from "./pptx.ts";
import { rtfStands } from "./rtf.ts";
import { docCompared, type Compared } from "./said.ts";
import type { DocStands, OldRead } from "./types.ts";
import { xlsStands } from "./xls.ts";
import { xlsxStands } from "./xlsx.ts";

export { formOf, type OldForm } from "./form.ts";
export type { Compared } from "./said.ts";

/** An old file as ao reads it, and how the file made from it is held against it; null for a new file that does not open. */
export type OldHeld =
  | { readonly kind: "read"; readonly against: (made: Uint8Array) => Compared | null }
  | Exclude<OldRead<never>, { readonly kind: "read" }>;

/**
 * The program that wrote a file, as the file names it, "LibreOffice/24.2.7.2$Linux_X86_64 …" said "LibreOffice 24.2";
 * null for a file that is none of `kind`.
 */
export function writtenBy(bytes: Uint8Array, kind: PackageKind): string | null {
  const opened = openPackage(bytes, DEFAULT_LIMITS, [kind]);
  if (!opened.ok) return null;
  const app = partXml(opened.doc, "/docProps/app.xml");
  const by = app?.ok === true ? /<Application>([A-Za-z ]+)\/(\d+\.\d+)/u.exec(app.xml.text) : null;
  return by === null ? "LibreOffice" : `${by[1] ?? ""} ${by[2] ?? ""}`;
}

/** An old file's reader joined to the reader of the file made from it and to what is said of the two. */
function held<T>(
  kind: PackageKind,
  read: (bytes: Uint8Array) => OldRead<T>,
  made: (doc: OpenDocument) => T | null,
  compared: (was: T, now: T) => Compared,
): (bytes: Uint8Array) => OldHeld {
  return (bytes) => {
    const old = read(bytes);
    if (old.kind !== "read") return old;
    return {
      kind: "read",
      against(file) {
        const opened = openPackage(file, DEFAULT_LIMITS, [kind]);
        const now = opened.ok ? made(opened.doc) : null;
        return now === null ? null : compared(old.stands, now);
      },
    };
  };
}

const document = (read: (bytes: Uint8Array) => OldRead<DocStands>) => held("wordprocessing", read, docxStands, docCompared);
const workbook = (read: (bytes: Uint8Array) => OldRead<BookStands>) => held("spreadsheet", read, xlsxStands, bookCompared);
const deck = (read: (bytes: Uint8Array) => OldRead<DeckStands>) => held("presentation", read, pptxStands, deckCompared);
const READERS: Partial<Record<OldForm, (bytes: Uint8Array) => OldHeld>> = {
  doc: document(docStands),
  odt: document(odtStands),
  rtf: document(rtfStands),
  xls: workbook(xlsStands),
  ods: workbook(odsStands),
  ppt: deck(pptStands),
  odp: deck(odpStands),
};

/** Reads an old file by its form; a file whose own bytes make a reader stop is unread, not a fault of the call. */
export function oldHeld(form: OldForm, bytes: Uint8Array): OldHeld {
  try {
    const isFlat = form === "written" && /<office:document\b/u.test(new TextDecoder("latin1").decode(bytes.subarray(0, 4096)));
    const why = isFlat ? "it is an OpenDocument file written as one text" : form === "written" ? "it is a web page or plain text under that name" : "its form is not the one its name says";
    return READERS[form]?.(bytes) ?? { kind: "unread", why };
  } catch (error) {
    return { kind: "unread", why: `its bytes do not read as its form asks (${error instanceof Error ? error.message : String(error)})` };
  }
}
