// The custom_shows holder: a p:custShow's p:sldLst names slides by relationship ids of
// presentation.xml's relationships, not by slide id (pml.xsd CT_CustomShow), and a show may reach a slide through a
// relationship p:sldIdLst does not use. On a slide deleted, every entry whose relationship reaches the slide's part
// goes and is listed, and so is a show left with no slides, which stays as an empty show.
import { partKey, relationshipsOf } from "../opc/index.ts";
import { attr, kid, kids, P, relId } from "../pml/xml.ts";
import { NO_EDITS, partTokens, type SlideHolder } from "./slide-holders.ts";

export const CUSTOM_SHOWS: SlideHolder = {
  kind: "custom_shows",
  deleted(d) {
    const main = d.state.deck.part;
    const t = partTokens(d.state.doc, main);
    const list = t === null ? undefined : kid(t, t.root, "custShowLst", P);
    if (t === null || list === undefined) return NO_EDITS;
    const reach = new Set(
      relationshipsOf(d.state.doc, main)
        .filter((r) => r.part !== null && partKey(r.part) === partKey(d.slide.part))
        .map((r) => r.id),
    );
    const edits: { part: typeof main; edit: { remove: number } }[] = [];
    const removed: string[] = [];
    for (const show of kids(t, list, "custShow", P)) {
      const sldLst = kid(t, show, "sldLst", P);
      const entries = sldLst === undefined ? [] : kids(t, sldLst, "sld", P);
      const hit = entries.filter((e) => reach.has(relId(t, e) ?? ""));
      if (hit.length === 0) continue;
      const name = attr(t, show, "name") ?? "";
      for (const e of hit) edits.push({ part: main, edit: { remove: e } });
      removed.push(`slide ${d.number} from custom show "${name}"`);
      if (hit.length === entries.length) removed.push(`custom show "${name}", left with no slides`);
    }
    return { ok: true, edits, unrelate: [], removed, changed: [] };
  },
};
