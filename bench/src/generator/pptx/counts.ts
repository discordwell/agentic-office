// The feature counts a generated deck declares, from the generator's own description. read-features.ts counts the
// same features in the written file with the bench's reader; a feature with no instance is left out of both.
import type { DeckFeature } from "./fixture.ts";
import type { GDeck, GPiece } from "./model.ts";

function walk(pieces: readonly GPiece[], depth = 0): { piece: GPiece; depth: number }[] {
  return pieces.flatMap((piece) => [
    { piece, depth },
    ...(piece.kind === "group" ? walk(piece.children, depth + 1) : []),
  ]);
}

const hasText = (runs: readonly { readonly text: string }[]): boolean =>
  runs.map((r) => r.text).join("") !== "";

export function countFeatures(deck: GDeck): Partial<Record<DeckFeature, number>> {
  const c: Partial<Record<DeckFeature, number>> = {};
  const add = (f: DeckFeature, n = 1): void => {
    if (n > 0) c[f] = (c[f] ?? 0) + n;
  };
  add("slides", deck.slides.length);
  add("sections", deck.sections?.length ?? 0);
  add("custom_shows", deck.customShows?.length ?? 0);
  add("media_parts", deck.media.length);
  add("embedded_workbooks", deck.charts.length);
  for (const s of deck.slides) {
    if (s.hidden === true) add("hidden_slides");
    if (s.notes !== undefined) add("notes_slides");
    if (s.layout === "Section Header") add("section_header_slides");
    if (s.transition !== undefined) add("transitions");
    if (s.darkColorMap === true) add("color_map_overrides");
    for (const { piece: p, depth } of walk(s.pieces)) {
      if (depth > 0) add("group_members");
      if (p.kind !== "group" && p.kind !== "connector" && p.ph !== undefined) add("placeholders");
      if (p.kind === "shape" && p.ph === undefined)
        add(p.textBox === true ? "text_boxes" : "shapes");
      const kinds = {
        picture: "pictures",
        table: "tables",
        chart: "charts",
        group: "groups",
        connector: "connectors",
      } as const;
      if (p.kind !== "shape") add(kinds[p.kind]);
      if (p.kind !== "shape") continue;
      for (const q of p.body?.paras ?? []) {
        if (!hasText(q.runs)) continue;
        add("paragraphs");
        if ((q.level ?? 1) >= 2) add("sub_points");
        for (const r of q.runs) {
          if (r.link !== undefined) add("url" in r.link ? "external_links" : "slide_links");
        }
      }
    }
    for (const a of s.animate ?? []) {
      const p = walk(s.pieces).find((w) => w.piece.name === a.piece)?.piece;
      const paras = p?.kind === "shape" ? (p.body?.paras.length ?? 0) : 0;
      add("effects", a.by === "paragraph" ? paras : 1);
      if (a.by === "paragraph") add("paragraph_builds");
    }
  }
  return c;
}
