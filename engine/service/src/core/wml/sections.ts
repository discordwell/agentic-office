// Where each header and footer shows, and whether the document restricts editing them. A section draws its own
// header of a kind when its properties name one, else the previous section's, which Word calls "Same as Previous".
// A first-page one shows only under w:titlePg, an even-page one only under the settings' w:evenAndOddHeaders.
import type { PageKind, StoryPlace } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import type { Relationship } from "../opc/index.ts";
import { attr, child, children, toggleOn, type Named } from "./names.ts";
import { sectionProps } from "./page-setup.ts";

type Kind = "default" | "first" | "even";
const KINDS: readonly Kind[] = ["default", "first", "even"];
const isKind = (s: string): s is Kind => (KINDS as readonly string[]).includes(s);
const REFERENCES: Readonly<Record<string, "hdr" | "ftr">> = {
  "w:headerReference": "hdr",
  "w:footerReference": "ftr",
};

function settingOn(settings: Named | null, name: string): boolean {
  if (settings === null || settings.name[settings.t.root] !== "w:settings") return false;
  const el = child(settings, settings.t.root, name);
  return el >= 0 && toggleOn(settings, el);
}

/** w:evenAndOddHeaders: odd and even pages draw different headers and footers. */
export const evenAndOddPages = (settings: Named | null): boolean =>
  settingOn(settings, "w:evenAndOddHeaders");

/** w:autoHyphenation: Word hyphenates the words that end its lines. */
export const hyphenated = (settings: Named | null): boolean => settingOn(settings, "w:autoHyphenation");

/** The sections, from 1, whose first page draws its own header and footer: w:titlePg, Word's Different First Page. */
export const firstPageSections = (n: Named): number[] =>
  sectionProps(n).flatMap((s, k) => {
    const title = child(n, s, "w:titlePg");
    return title >= 0 && toggleOn(n, title) ? [k + 1] : [];
  });

/** w:trackRevisions: Word records each edit to the document as a tracked change. */
export const tracksRevisions = (settings: Named | null): boolean =>
  settingOn(settings, "w:trackRevisions");

const PROTECTED = ["readOnly", "comments", "forms", "trackedChanges"] as const;
/** What Word's Restrict Editing leaves a person: nothing, comments, form fields, or edits that are all tracked. */
export type ProtectionKind = (typeof PROTECTED)[number];

/** The Restrict Editing the settings enforce (w:documentProtection), null for none. */
export function protectionKind(settings: Named | null): ProtectionKind | null {
  if (settings === null || settings.name[settings.t.root] !== "w:settings") return null;
  const p = child(settings, settings.t.root, "w:documentProtection");
  if (p < 0) return null;
  const enforced = ["1", "true", "on"].includes(attr(settings, p, "w", "enforcement") ?? "");
  const edit = attr(settings, p, "w", "edit");
  return enforced ? (PROTECTED.find((k) => k === edit) ?? null) : null;
}

/**
 * Whether it is read only, comments only or forms only: no header or footer may be edited until its owner stops the
 * protection. Tracked-changes-only protection restricts nothing the core writes.
 */
export const editingRestricted = (settings: Named | null): boolean =>
  !["trackedChanges", null].includes(protectionKind(settings));

function pagesOf(kind: Kind, firstPage: boolean, evenOdd: boolean): PageKind | null {
  if (kind === "first") return firstPage ? "first" : null;
  if (kind === "even") return evenOdd ? "even" : null;
  return evenOdd ? "odd" : firstPage ? "other" : "every";
}

/**
 * The header and footer references of the main part's sections that name the part the section before shows of their
 * kind, by token. Such a section shows the section before's, as one that names none does: python-docx's add_section
 * copies the references so. Every reader of whether a section's header or footer is its own reads this.
 */
export function followingReferences(n: Named, rels: readonly Relationship[]): Set<number> {
  const byId = new Map(rels.map((r) => [r.id, r.part]));
  const out = new Set<number>();
  const before = new Map<string, PartName>();
  for (const s of sectionProps(n)) {
    const own = new Map<string, PartName>();
    for (const c of children(n, s)) {
      const which = REFERENCES[n.name[c] ?? ""];
      const part = byId.get(attr(n, c, "r", "id") ?? "") ?? null;
      const key = `${which ?? ""} ${attr(n, c, "w", "type") ?? "default"}`;
      if (which === undefined || part === null) continue;
      if (before.get(key) === part) out.add(c);
      else own.set(key, part);
    }
    for (const [key, part] of own) before.set(key, part);
  }
  return out;
}

/**
 * The header and footer parts section properties `sect` would draw of each kind, as "hdr first", whether or not its
 * pages show that kind: its own, else the nearest section's before it (Same as Previous). `own`: the keys it names.
 */
export function partsAt(
  n: Named,
  rels: readonly Relationship[],
  sect: number,
): { readonly parts: ReadonlyMap<string, PartName>; readonly own: ReadonlySet<string> } {
  const byId = new Map(rels.map((r) => [r.id, r.part]));
  const follows = followingReferences(n, rels);
  const parts = new Map<string, PartName>();
  for (const s of sectionProps(n)) {
    const own = new Set<string>();
    for (const c of children(n, s)) {
      const which = REFERENCES[n.name[c] ?? ""];
      const part = byId.get(attr(n, c, "r", "id") ?? "") ?? null;
      const key = `${which ?? ""} ${attr(n, c, "w", "type") ?? "default"}`;
      if (which === undefined || part === null || follows.has(c)) continue;
      parts.set(key, part);
      own.add(key);
    }
    if (s === sect) return { parts, own };
  }
  return { parts, own: new Set() };
}

/** Each header and footer part with the sections and pages it shows on, from the main part's section properties. */
export function placesOf(
  n: Named,
  rels: readonly Relationship[],
  evenOdd: boolean,
): Map<PartName, StoryPlace[]> {
  const byId = new Map(rels.map((r) => [r.id, r.part]));
  const follows = followingReferences(n, rels);
  const out = new Map<PartName, StoryPlace[]>();
  const before = { hdr: new Map<Kind, PartName>(), ftr: new Map<Kind, PartName>() };
  for (const [k, s] of sectionProps(n).entries()) {
    const title = child(n, s, "w:titlePg");
    const firstPage = title >= 0 && toggleOn(n, title);
    const own = { hdr: new Map<Kind, PartName>(), ftr: new Map<Kind, PartName>() };
    for (const c of children(n, s)) {
      const which = REFERENCES[n.name[c] ?? ""];
      const part = byId.get(attr(n, c, "r", "id") ?? "") ?? null;
      const kind = attr(n, c, "w", "type") ?? "default";
      if (which !== undefined && part !== null && isKind(kind) && !follows.has(c))
        own[which].set(kind, part);
    }
    for (const which of ["hdr", "ftr"] as const)
      for (const kind of KINDS) {
        const mine = own[which].get(kind);
        const part = mine ?? before[which].get(kind);
        const pages = pagesOf(kind, firstPage, evenOdd);
        if (part === undefined) continue;
        before[which].set(kind, part);
        if (pages === null) continue;
        const place: StoryPlace = { section: k + 1, pages, linked: mine === undefined };
        out.set(part, [...(out.get(part) ?? []), place]);
      }
  }
  return out;
}
