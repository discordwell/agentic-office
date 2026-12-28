// What does not come from a file into the joined one: a file that cannot be joined and why, and what of one stays
// behind, so that nothing goes without a word. A password is its owner's: a file one protects is joined only as the
// first, whose protection the joined file keeps.
import type { OpenDocument } from "@agentic-office/contracts";
import { PartPlan } from "../deck-write/parts.ts";
import { CONTENT_TYPES_PART, mainDocumentPart, partXml, relationshipsOf, replaceParts, type PackageResult } from "../opc/index.ts";
import { child, protectionOf, type Protection } from "../wml/index.ts";
import type { FileRead } from "./file.ts";

/** What of a file the joined one does not have. `editing`: what its protection let a person do. */
export type Behind =
  | { readonly k: "macros" | "prompts" | "signature" | "mailMerge" }
  | { readonly k: "protection"; readonly editing: Protection["kind"] };

/** What stays behind, as words after the name of its file. */
export const BEHIND_SAID: Readonly<Record<Exclude<Behind["k"], "protection">, string>> = {
  macros: "its macros, as a .docx holds none",
  signature: "its signature, which was of that file alone",
  prompts: "the prompts of its form fields: one emptied in Word shows Word's own",
  mailMerge: "the link to its mail merge's list",
};

const MACROS = /\/(?:vbaProject|wordVbaData|keyMapCustomizations|attachedToolbars)$/u;
const SIGNED = /\/digital-signature\/origin$/u;
const PREVIEW = /\/metadata\/thumbnail$/u;
/** The main part's content types of a file with macros and of a template, which a .docx is neither of. */
const OTHER_MAIN =
  /application\/vnd\.(?:ms-word\.(?:document\.macroEnabled|template\.macroEnabledTemplate)|openxmlformats-officedocument\.wordprocessingml\.template)\.main\+xml/giu;
const MAIN = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

/** Why a file cannot go into a joined one, or null. `leads`: its package is the joined file's. */
export function cannotJoin(doc: OpenDocument, leads: boolean): string | null {
  if (relationshipsOf(doc, null).some((r) => r.type.startsWith("http://purl.oclc.org/ooxml/")))
    return "is saved as Strict Open XML, which ao does not join: save it in Word as Word Document (*.docx) and join that";
  if (!leads && protectionOf(doc)?.password === true)
    return "is protected with a password (Word's Restrict Editing), which the joined file would not keep: whoever has the password stops the protection, or it goes first, so that its protection holds for the whole file";
  return null;
}

/** What stays behind of a file. */
export function staysOf(f: FileRead, leads: boolean): Behind[] {
  const out: Behind[] = [];
  if (relationshipsOf(f.doc, f.main).some((r) => MACROS.test(r.type))) out.push({ k: "macros" });
  if (relationshipsOf(f.doc, null).some((r) => SIGNED.test(r.type))) out.push({ k: "signature" });
  if (leads) return out;
  const own = f.held.some((n) => n.name.some((x, i) => x === "w:placeholder" && n.name[n.t.parent[i] ?? -1] === "w:sdtPr"));
  if (own && f.rels.some((r) => r.type.endsWith("/glossaryDocument"))) out.push({ k: "prompts" });
  if (f.settings !== null && child(f.settings, f.settings.t.root, "w:mailMerge") >= 0) out.push({ k: "mailMerge" });
  const editing = protectionOf(f.doc)?.kind;
  if (editing !== undefined) out.push({ k: "protection", editing });
  return out;
}

/** The first file's package without what is of that file alone, its macros, signature and preview, as a .docx is. */
export function plainPackage(doc: OpenDocument): PackageResult {
  const main = mainDocumentPart(doc);
  const plan = new PartPlan(doc);
  const gone = [
    ...relationshipsOf(doc, main).flatMap((r) => (MACROS.test(r.type) ? [{ from: main, id: r.id }] : [])),
    ...relationshipsOf(doc, null).flatMap((r) => (SIGNED.test(r.type) || PREVIEW.test(r.type) ? [{ from: null, id: r.id }] : [])),
  ];
  for (const { from, id } of gone) plan.unrelate(from, id);
  const built = gone.length === 0 ? ({ ok: true, doc } as const) : plan.build();
  return built.ok ? asDocument(built.doc) : built;
}

/** A template, or a file whose macros are gone, as the document that a .docx is. */
export function asDocument(doc: OpenDocument): PackageResult {
  const types = partXml(doc, CONTENT_TYPES_PART);
  const text = types?.ok === true ? types.xml.text : "";
  const now = text.replace(OTHER_MAIN, MAIN);
  return now === text ? { ok: true, doc } : replaceParts(doc, [{ part: CONTENT_TYPES_PART, text: now }]);
}
