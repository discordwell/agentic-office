// @agentic-office/service/ao/from-old: what stands in a file of an older or a neighbouring form, counted beside the
// file of today's form made from it.
import { DEFAULT_LIMITS, openPackage, partXml, type PackageKind } from "../../core/opc/index.ts";
import { docStands } from "./doc.ts";
import { docxStands } from "./docx.ts";
import type { OldForm } from "./form.ts";
import { odtStands } from "./odt.ts";
import { rtfStands } from "./rtf.ts";
import { docCompared, type Compared } from "./said.ts";
import type { DocStands, OldRead } from "./types.ts";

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

const DOCUMENTS: Partial<Record<OldForm, (bytes: Uint8Array) => OldRead<DocStands>>> = {
  doc: docStands,
  odt: odtStands,
  rtf: rtfStands,
};

/** Reads an old file by its form; a file whose own bytes make a reader stop is unread, not a fault of the call. */
export function oldHeld(form: OldForm, bytes: Uint8Array): OldHeld {
  try {
    return heldIn(form, bytes);
  } catch (error) {
    return { kind: "unread", why: `its bytes do not read as its form asks (${error instanceof Error ? error.message : String(error)})` };
  }
}

function heldIn(form: OldForm, bytes: Uint8Array): OldHeld {
  const document = DOCUMENTS[form]?.(bytes);
  if (document === undefined)
    return { kind: "unread", why: form === "written" ? "it is a web page or plain text under that name" : "its form is not the one its name says" };
  if (document.kind !== "read") return document;
  return {
    kind: "read",
    against(made) {
      const opened = openPackage(made, DEFAULT_LIMITS);
      return opened.ok ? docCompared(document.stands, docxStands(opened.doc)) : null;
    },
  };
}
