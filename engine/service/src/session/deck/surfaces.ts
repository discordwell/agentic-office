// What a deck receipt proves unchanged: each slide, the layouts, each master and each master's theme by the parts that
// hold them, byte for byte against the draft before; every other part one by one. A slide is unchanged when its part
// and its relationships are; the relationships of a slide that changed count as a part.
import type { DeckSurfaceFact, OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { bindDeckAnchors } from "../../core/anchors/deck-bind.ts";
import { packageParts, partBytes, partKey, relationshipsPartOf } from "../../core/opc/index.ts";
import type { DeckState } from "../../core/pieces/index.ts";

function bytesOf(doc: OpenDocument, name: string): Uint8Array | null {
  const b = partBytes(doc, name);
  return b === undefined || !b.ok ? null : b.bytes;
}

function same(a: OpenDocument, b: OpenDocument, name: string): boolean {
  const x = bytesOf(a, name);
  const y = bytesOf(b, name);
  return x !== null && y !== null && x.length === y.length && x.every((v, i) => v === y[i]);
}

const unchanged = (surface: DeckSurfaceFact["surface"]): DeckSurfaceFact => ({
  surface,
  state: "proven_unchanged",
  proof: "bytes_equal",
});
const changed = (surface: DeckSurfaceFact["surface"]): DeckSurfaceFact => ({
  surface,
  state: "proven_changed",
  proof: "unit_diff",
});

export function surfacesOf(before: DeckState, after: DeckState): DeckSurfaceFact[] {
  const a = before.doc;
  const b = after.doc;
  const names = new Map<string, PartName>();
  for (const p of [...packageParts(a), ...packageParts(b)]) names.set(partKey(p.name), p.name);
  const taken = new Set<string>();
  const take = (name: PartName): string => {
    taken.add(partKey(name));
    return name;
  };
  const out: DeckSurfaceFact[] = [];
  const bound = bindDeckAnchors(before.deck, before.anchors);
  for (const s of before.deck.slides) {
    const anchor = bound.anchorOf(s.key, "slide", []);
    if (anchor === null) continue;
    const rels = relationshipsPartOf(s.part);
    const own = same(a, b, take(s.part));
    const relsSame = names.has(partKey(rels)) ? same(a, b, take(rels)) : true;
    out.push(own && relsSame ? unchanged({ slide: anchor }) : changed({ slide: anchor }));
    if (!(own && relsSame) && names.has(partKey(rels)))
      out.push(relsSame ? unchanged({ part: rels }) : changed({ part: rels }));
  }
  const group = (parts: readonly PartName[], surface: DeckSurfaceFact["surface"]): void => {
    const all = parts
      .flatMap((p) => [p, relationshipsPartOf(p)])
      .filter((p) => names.has(partKey(p)));
    if (all.length === 0) return;
    out.push(all.every((p) => same(a, b, take(p))) ? unchanged(surface) : changed(surface));
  };
  group(
    before.deck.masters.flatMap((m) => m.layouts.map((l) => l.part)),
    { named: "layouts" },
  );
  for (const m of before.deck.masters) group([m.part], { named: "masters" });
  for (const m of before.deck.masters)
    if (m.theme.part !== null && !taken.has(partKey(m.theme.part))) {
      out.push(
        same(a, b, take(m.theme.part))
          ? unchanged({ named: "theme" })
          : changed({ named: "theme" }),
      );
    }
  for (const [k, name] of names)
    if (!taken.has(k))
      out.push(same(a, b, name) ? unchanged({ part: name }) : changed({ part: name }));
  return out;
}
