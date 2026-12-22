// Word's Restrict Editing (w:documentProtection, ECMA-376 17.15.1.29), as enforced: what a person may still do in the
// document until its owner stops the protection, and whether the owner left a part of it open. It is turned on and off
// as Word does for a file with no password; one with a password is its owner's to stop.
import type { OpenDocument } from "@agentic-office/contracts";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { attributesOf, TOKEN } from "../xml/index.ts";
import { child, children, toggleOn, type Named } from "./names.ts";
import { sectionProps } from "./page-setup.ts";
import { protectionKind, type ProtectionKind } from "./sections.ts";
import { withSetting } from "./settings.ts";
import { namedPart, related } from "./stories.ts";

export interface Protection {
  readonly kind: ProtectionKind;
  /** Ranges anyone may edit (w:permStart), or under forms a section whose w:formProt is off. */
  readonly open: boolean;
  /** Only its password stops it: the hash of one is kept with it (17.15.1.29's hash, or hashValue in later files). */
  readonly password: boolean;
}

const SETTING = "documentProtection";
/** The hash of a password, as an attribute names it: w:hash, or w:hashValue. */
const HASH = /(?:^|:)hash(?:Value)?$/u;

function withPassword(settings: Named | null): boolean {
  const el = settings === null ? -1 : child(settings, settings.t.root, `w:${SETTING}`);
  return (
    settings !== null &&
    el >= 0 &&
    attributesOf(settings.t, el).some((a) => HASH.test(a.name) && a.raw !== "")
  );
}

/** The settings part's text with this protection enforced and no password, or with none. */
export const withProtection = (settings: Named, kind: ProtectionKind | null): string =>
  withSetting(settings, SETTING, (el) =>
    kind === null ? "" : `<${el(SETTING)} ${el("edit")}="${kind}" ${el("enforcement")}="1"/>`,
  );

/** A content control Word keeps a part of its own in, as a table of contents: no field to fill in (17.5.2). */
const BUILT = new Set(["w:docPartObj", "w:docPartList", "w:bibliography", "w:citation"]);
const holdsBuilt = (n: Named, sdt: number): boolean => {
  const pr = child(n, sdt, "w:sdtPr");
  return pr >= 0 && children(n, pr).some((c) => BUILT.has(n.name[c] ?? ""));
};

/** Whether the body holds a field a person can fill in under forms protection: a content control or an older one. */
export function hasFormFields(doc: OpenDocument): boolean {
  const n = namedPart(doc, mainDocumentPart(doc));
  return n?.name.some((x, i) => x === "w:ffData" || (x === "w:sdt" && n.t.kind[i] === TOKEN.start && !holdsBuilt(n, i))) === true;
}

/** What the document's settings enforce; null where they enforce nothing. */
export function protectionOf(doc: OpenDocument): Protection | null {
  const main = mainDocumentPart(doc);
  const settings = namedPart(doc, related(relationshipsOf(doc, main), "settings"));
  const kind = protectionKind(settings);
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
  return { kind, open, password: withPassword(settings) };
}
