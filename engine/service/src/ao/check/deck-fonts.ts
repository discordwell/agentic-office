// Chinese, Japanese and Korean words of a slide whose own typeface was set for Latin letters alone.
import type { FontRef } from "@agentic-office/contracts";
import { every, slideName, type DeckRead } from "./deck-things.ts";
import { fontsSaid, unsetIn, type Unset } from "./fonts.ts";
import type { Finding } from "./things.ts";

const face = (f: FontRef | undefined): string => (f !== undefined && "name" in f ? f.name : "");

const unset = ({ deck }: DeckRead): Unset[] =>
  deck.slides.flatMap((s) =>
    every(s.pieces)
      .flatMap((p) => [p.text, ...(p.table?.rows ?? []).flatMap((r) => r.cells.map((c) => c.text))])
      .flatMap((b) => (b?.paragraphs ?? []).flatMap((x) => x.runs))
      .flatMap((r) => (r.kind === "text" ? unsetIn(r.text, face(r.props.font), face(r.props.ea)) : []))
      .map((u) => ({ ...u, at: slideName(deck, s) })),
  );

export const deckFonts = (was: DeckRead | null, now: DeckRead): Finding[] =>
  fontsSaid(was === null ? [] : unset(was), unset(now), {
    whole: "the deck",
    own: "the deck",
    fix: (font) => `Set the run's East Asian typeface too: <a:ea typeface="${font}"/> beside its <a:latin>`,
  });
