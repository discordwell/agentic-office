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

/** w:trackRevisions: Word records each edit to the document as a tracked change. */
export const tracksRevisions = (settings: Named | null): boolean =>
  settingOn(settings, "w:trackRevisions");

/**
 * Word's Restrict Editing, enforced as read only, comments only or forms only: no header or footer may be edited
 * until its owner stops the protection. Tracked-changes-only protection restricts nothing the core writes.
 */
export function editingRestricted(settings: Named | null): boolean {
  if (settings === null || settings.name[settings.t.root] !== "w:settings") return false;
  const p = child(settings, settings.t.root, "w:documentProtection");
  if (p < 0) return false;
  const enforced = ["1", "true", "on"].includes(attr(settings, p, "w", "enforcement") ?? "");
  return (
    enforced && ["readOnly", "comments", "forms"].includes(attr(settings, p, "w", "edit") ?? "")
  );
}

function pagesOf(kind: Kind, firstPage: boolean, evenOdd: boolean): PageKind | null {
  if (kind === "first") return firstPage ? "first" : null;
  if (kind === "even") return evenOdd ? "even" : null;
  return evenOdd ? "odd" : firstPage ? "other" : "every";
}

/** Each header and footer part with the sections and pages it shows on, from the main part's section properties. */
export function placesOf(
  n: Named,
  rels: readonly Relationship[],
  evenOdd: boolean,
): Map<PartName, StoryPlace[]> {
  const byId = new Map(rels.map((r) => [r.id, r.part]));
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
      if (which !== undefined && part !== null && isKind(kind)) own[which].set(kind, part);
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
