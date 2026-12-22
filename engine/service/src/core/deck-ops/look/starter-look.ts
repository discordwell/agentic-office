// set_file's look: a deck made from the starter in another main and second colour, another graphic on its title and
// section slides, and other faces. Only what differs from the look the deck has is written: the theme's twelve colours,
// its two faces, and the graphic's shapes in the two layouts, so what else was put on a layout stays.
import type { RefusalReason } from "@agentic-office/contracts";
import type { DeckLook, ThemeSlot } from "@agentic-office/types";
import { MOTIFS } from "../../starters/cover-art.ts";
import { coloursOf } from "../../starters/look-colours.ts";
import { LOOK_FACES, lookOf, motifSplices } from "../../starters/look.ts";
import { invalid } from "./resolve.ts";
import type { LookWork } from "./work.ts";

/** The slots the main colour gives, which stay as they are where the second one alone changes. */
const OF_MAIN: ReadonlySet<string> = new Set(["dk1", "lt1", "dk2", "lt2", "accent1", "hlink"]);

const listed = (xs: readonly string[]): string => `one of: ${xs.join(", ")}`;

export function planLook(w: LookWork, to: DeckLook, index: number): RefusalReason | null {
  const at = `ops[${index}].file.look`;
  const { deck } = w.state;
  const master = deck.masters[0];
  const was = master === undefined || deck.masters.length > 1 ? null : lookOf(master);
  if (master === undefined || was === null || master.theme.part === null)
    return invalid(at, "this deck is not one made from the starter", "its theme's colours, by set_theme");
  const colours = coloursOf(to.main, to.second);
  if (colours === null) return invalid(at, `${to.main} and ${to.second}`, "a main and a second colour of the look");
  const motif = MOTIFS.find((m) => m === to.motif);
  if (motif === undefined) return invalid(`${at}.motif`, to.motif, listed(MOTIFS));
  const face = [to.heading, to.body].find((f) => ![...LOOK_FACES, was.heading, was.body].includes(f));
  if (face !== undefined) return invalid(at, face, listed(LOOK_FACES));

  const theme = w.theme(master.theme.part);
  // Where the look comes with colours just set by themselves, the main one may be among them, so every other slot follows.
  const kept: ReadonlySet<string> = new Set(to.keeps);
  const mainNew = to.main !== was.main || kept.size > 0;
  for (const [slot, hex] of colours.colours)
    if ((mainNew || (to.second !== was.second && !OF_MAIN.has(slot))) && !kept.has(slot))
      theme.colors.set(slot as ThemeSlot, hex);
  if (to.heading !== was.heading) theme.major = to.heading;
  if (to.body !== was.body) theme.minor = to.body;
  if (motif !== was.motif)
    for (const { layout, splices } of motifSplices(master, motif))
      for (const s of splices) w.splice(layout.part, s);
  deck.slides.forEach((s, i) => {
    w.themeReach.add(i);
    if (to.heading === was.heading && to.body === was.body) return;
    s.pieces.forEach((_, k) => w.changed(s, w.d.bound.anchorOf(s.key, "piece", [k])));
  });
  w.facts.deckWide.push(
    `look ${to.main} and ${to.second}, ${motif}, ${to.heading} and ${to.body}: ${deck.slides.length} slides`,
  );
  return null;
}
