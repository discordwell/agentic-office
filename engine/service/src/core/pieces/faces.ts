// The faces a deck declares: its themes' heading and body faces and every face its list styles and bullets name, in
// masters, layouts, their placeholders, the notes master and p:defaultTextStyle. A run in one of these that differs
// from its class differs in its look; a run in a face the deck never names is font_not_in_theme, because it will
// follow no theme change and no other text uses it.
import { faceOf, type DeckModel, type ListStyle, type ThemeModel } from "../pml/index.ts";

function listFaces(list: ListStyle | null | undefined, theme: ThemeModel, out: Set<string>): void {
  for (const p of list?.values() ?? []) {
    const f = p.defRun?.font;
    if (f !== undefined) out.add(faceOf(f, theme).toLowerCase());
    const b = p.bullet;
    if (b?.kind === "char" && b.font !== null) out.add(faceOf(b.font, theme).toLowerCase());
  }
}

const cache = new WeakMap<DeckModel, ReadonlySet<string>>();

export function declaredFaces(deck: DeckModel): ReadonlySet<string> {
  const hit = cache.get(deck);
  if (hit !== undefined) return hit;
  const out = new Set<string>();
  const themes = [
    ...deck.masters.map((m) => m.theme),
    ...(deck.notesMaster === null ? [] : [deck.notesMaster.theme]),
  ];
  for (const t of themes)
    for (const f of [t.fonts.major.latin, t.fonts.minor.latin])
      if (f !== null) out.add(f.toLowerCase());
  for (const m of deck.masters) {
    for (const s of [m.txStyles.title, m.txStyles.body, m.txStyles.other])
      listFaces(s, m.theme, out);
    for (const ph of [...m.placeholders, ...m.layouts.flatMap((l) => l.placeholders)])
      listFaces(ph.lstStyle, m.theme, out);
    listFaces(deck.defaultTextStyle, m.theme, out);
  }
  const nm = deck.notesMaster;
  if (nm !== null) {
    listFaces(nm.body, nm.theme, out);
    for (const ph of nm.placeholders) listFaces(ph.lstStyle, nm.theme, out);
  }
  cache.set(deck, out);
  return out;
}
