// The generator's features counted in a written deck by the bench's reader, never by the generator's own model, so a
// check can hold each declared count to the file.
import { walkPieces } from "../../pptx/census/index.ts";
import { layoutOf } from "../../pptx/inherit/index.ts";
import { paragraphText, type DeckRead, type PieceRead } from "../../pptx/reader/index.ts";
import type { DeckFeature } from "./fixture.ts";

const KINDS: Partial<Record<PieceRead["kind"], DeckFeature>> = {
  picture: "pictures",
  table: "tables",
  chart: "charts",
  group: "groups",
  connector: "connectors",
  shape: "shapes",
};

export function readFeatures(deck: DeckRead): Partial<Record<DeckFeature, number>> {
  const c: Partial<Record<DeckFeature, number>> = {};
  const add = (f: DeckFeature, n = 1): void => {
    if (n > 0) c[f] = (c[f] ?? 0) + n;
  };
  add("slides", deck.slides.length);
  add("sections", deck.sections.length);
  add("custom_shows", deck.customShows.length);
  add("media_parts", deck.parts.filter((p) => p.name.startsWith("ppt/media/")).length);
  add("embedded_workbooks", deck.parts.filter((p) => p.name.startsWith("ppt/embeddings/")).length);
  for (const s of deck.slides) {
    if (s.hidden) add("hidden_slides");
    if (s.notes !== null) add("notes_slides");
    if (layoutOf(deck, s)?.name === "Section Header") add("section_header_slides");
    if (s.transition !== null) add("transitions");
    if (s.clrMapOvr !== null) add("color_map_overrides");
    add("effects", s.timing?.effects.length ?? 0);
    add("paragraph_builds", s.timing?.builds.filter((b) => b.build === "p").length ?? 0);
    for (const { path, piece } of walkPieces(s.pieces)) {
      if (path.length > 1) add("group_members");
      if (piece.placeholder !== null) add("placeholders");
      else if (piece.kind === "text") add("text_boxes");
      const kind = KINDS[piece.kind];
      if (kind !== undefined) add(kind);
      for (const p of piece.text?.paragraphs ?? []) {
        if (paragraphText(p) === "") continue;
        add("paragraphs");
        if (p.level >= 2) add("sub_points");
        for (const r of p.runs) {
          const link = r.kind === "math" ? undefined : r.props.link;
          if (link === undefined) continue;
          if (link.action?.includes("hlinksldjump") === true) add("slide_links");
          else if (s.rels.find((x) => x.id === link.rel)?.external === true) add("external_links");
        }
      }
    }
  }
  return c;
}
