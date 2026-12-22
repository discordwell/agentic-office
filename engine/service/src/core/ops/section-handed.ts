// The header and footer references that change places between a section and the breaks written into it under tracking
// (section.ts): Word tracks no reference, so what Reject leaves a section is what its own properties name.
import type { AnchorId, PartName } from "@agentic-office/types";
import { relationshipsOf } from "../opc/index.ts";
import { attr, child, referencesOf, sectionProps, type Named } from "../wml/index.ts";
import type { HdrFtr, HeldBack, OwnCopy } from "./section-own.ts";
import type { Context } from "./targets.ts";

export const REFERENCE: Readonly<Record<string, HdrFtr>> = {
  "w:headerReference": "hdr",
  "w:footerReference": "ftr",
};

/** The kinds of pages a reference names its header or footer for (w:type). */
const KINDS = ["default", "first", "even"] as const;

/** A reference a pending break holds, which a section after it takes in place of its copy. */
export interface Handed {
  /** The break's w:sectPr. */
  readonly holder: number;
  /** The reference in it. */
  readonly ref: number;
  /** The break's section mark. */
  readonly mark: AnchorId | null;
}

/** Whether section properties end a paragraph whose mark is a pending insertion: rejecting it takes them away. */
function endsInserted(n: Named, sect: number): boolean {
  const pPr = n.t.parent[sect] ?? -1;
  const rPr = n.name[pPr] === "w:pPr" ? child(n, pPr, "w:rPr") : -1;
  return rPr >= 0 && child(n, rPr, "w:ins") >= 0;
}

/**
 * The reference a copy for section `sect` changes places with: the one of its kind the section shows through breaks
 * that are all pending insertions. Word tracks no reference, and a rejected break hands its own on only to a section
 * that has none of the kind (carry.ts), so a copy written in `sect` would stay after Reject and the reference it named
 * before the breaks would be gone. With the copy in the break and the reference in `sect`, Reject takes the copy away
 * with the break. Null where a break that stays is between them, or the reference follows the section before's.
 */
export function handedBy(
  c: Context,
  n: Named,
  follows: ReadonlySet<number>,
  sect: number,
  copy: Pick<OwnCopy, "which" | "kind">,
): Handed | null {
  const all = sectionProps(n);
  for (let k = all.indexOf(sect) - 1; k >= 0; k--) {
    const holder = all[k] ?? -1;
    if (!endsInserted(n, holder)) return null;
    const ref = referencesOf(n, holder).find(
      (r) =>
        REFERENCE[n.name[r] ?? ""] === copy.which &&
        (attr(n, r, "w", "type") ?? "default") === copy.kind,
    );
    if (ref !== undefined)
      return follows.has(ref) ? null : { holder, ref, mark: markOf(c, holder) };
  }
  return null;
}

/** The anchor of the section mark that shows `sect`, or null for the body's own section properties. */
export function markOf(c: Context, sect: number): AnchorId | null {
  for (const s of c.bound.stories)
    for (const [i, b] of s.story.blocks.entries())
      if (b.source.k === "sect" && b.source.para.sect === sect) return s.anchors[i] ?? null;
  return null;
}

/** A reference's kind: "ftr first". */
const keyOf = (n: Named, r: number): string =>
  `${REFERENCE[n.name[r] ?? ""] ?? ""} ${attr(n, r, "w", "type") ?? "default"}`;

/**
 * The headers and footers of the `own` kinds that such breaks took from section `sect` and its pages do not show: a
 * first page's, whose setting stays with the part where the section began. The section takes back their references
 * too, each with a copy to the break, so Reject leaves it every one it named.
 */
export function heldBack(
  c: Context,
  at: { readonly n: Named; readonly part: PartName; readonly sect: number },
  follows: ReadonlySet<number>,
  own: ReadonlySet<HdrFtr>,
): HeldBack[] {
  const parts = new Map(relationshipsOf(c.state.doc, at.part).map((r) => [r.id, r.part]));
  const named = new Set(referencesOf(at.n, at.sect).map((r) => keyOf(at.n, r)));
  return [...own].flatMap((which) =>
    KINDS.flatMap((kind) => {
      const h = named.has(`${which} ${kind}`) ? null : handedBy(c, at.n, follows, at.sect, { which, kind });
      const source = h === null ? null : (parts.get(attr(at.n, h.ref, "r", "id") ?? "") ?? null);
      return source === null ? [] : [{ which, kind, source }];
    }),
  );
}
/**
 * The references section `sect` names again beside the pending breaks that took them, once it takes back one of them
 * for a copy (`handed`): a rejected break hands its own on only to a section that has none of its kinds (carry.ts), so
 * those the section does not name, and takes no story of its own for (`taken`), would be lost with the break.
 */
export function besideHanded(
  c: Context,
  n: Named,
  follows: ReadonlySet<number>,
  sect: number,
  handed: readonly (Handed | null)[],
  taken: readonly { readonly which: HdrFtr; readonly kind: OwnCopy["kind"] }[],
): number[] {
  if (handed.every((h) => h === null)) return [];
  const has = new Set([
    ...referencesOf(n, sect).map((r) => keyOf(n, r)),
    ...taken.map((x) => `${x.which} ${x.kind}`),
  ]);
  return (["hdr", "ftr"] as const).flatMap((which) =>
    KINDS.flatMap((kind) => {
      const h = has.has(`${which} ${kind}`) ? null : handedBy(c, n, follows, sect, { which, kind });
      return h === null ? [] : [h.ref];
    }),
  );
}
