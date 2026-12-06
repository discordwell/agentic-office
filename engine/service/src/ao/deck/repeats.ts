// A paragraph's line copied with its anchor: an anchor names one paragraph, so its first line in the folder's order is
// that paragraph and every later line with it is a new line of the same words.
import type { ParaNode, PieceNode, SlideDoc } from "./tree.ts";

function paras(xs: readonly ParaNode[], seen: Set<string>): ParaNode[] {
  return xs.map((x) => {
    if (x.anchor === null) return x;
    if (!seen.has(x.anchor)) {
      seen.add(x.anchor);
      return x;
    }
    return { ...x, anchor: null };
  });
}

function pieces(ps: readonly PieceNode[], seen: Set<string>): PieceNode[] {
  return ps.map((p) => ({ ...p, paras: paras(p.paras, seen), members: pieces(p.members, seen) }));
}

/** The slide docs in order, each repeat of a paragraph's anchor taken off its later lines; a copied slide's kept. */
export function withoutRepeats<T extends { readonly doc: SlideDoc; readonly copyOf: unknown }>(
  docs: readonly T[],
): T[] {
  const seen = new Set<string>();
  return docs.map((d) =>
    d.copyOf !== null
      ? d
      : {
          ...d,
          doc: {
            ...d.doc,
            pieces: pieces(d.doc.pieces, seen),
            notes:
              d.doc.notes === null
                ? null
                : { ...d.doc.notes, paras: paras(d.doc.notes.paras, seen) },
          },
        },
  );
}
