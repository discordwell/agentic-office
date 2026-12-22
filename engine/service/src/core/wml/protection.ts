// Word's Restrict Editing (w:documentProtection, ECMA-376 17.15.1.29), as enforced: what a person may still do in the
// document until its owner stops the protection, and whether the owner left a part of it open.
import type { OpenDocument } from "@agentic-office/contracts";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { child, toggleOn } from "./names.ts";
import { sectionProps } from "./page-setup.ts";
import { protectionKind, type ProtectionKind } from "./sections.ts";
import { namedPart, related } from "./stories.ts";

export interface Protection {
  readonly kind: ProtectionKind;
  /** Ranges anyone may edit (w:permStart), or under forms a section whose w:formProt is off. */
  readonly open: boolean;
}

/** What the document's settings enforce; null where they enforce nothing. */
export function protectionOf(doc: OpenDocument): Protection | null {
  const main = mainDocumentPart(doc);
  const kind = protectionKind(namedPart(doc, related(relationshipsOf(doc, main), "settings")));
  const n = kind === null ? null : namedPart(doc, main);
  if (kind === null || n === null) return null;
  const formsOff = (s: number): boolean => {
    const el = child(n, s, "w:formProt");
    return el >= 0 && !toggleOn(n, el);
  };
  const open =
    kind === "forms"
      ? sectionProps(n).some(formsOff)
      : kind !== "trackedChanges" && n.name.includes("w:permStart");
  return { kind, open };
}
