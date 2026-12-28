// A piece's colour unlike that of the deck's others like it is a ⚑ to answer only where the others' colour could be
// read on what this piece's words are on: a white title on a slide with a dark background of its own is coloured for it.
import type { DeckFlag, ParagraphView, PieceView } from "@agentic-office/contracts";
import { contrast } from "@agentic-office/service/core/checks";
import { drawColor } from "@agentic-office/service/core/pml";
import type { ColorRef } from "@agentic-office/types";
import type { WordsOn } from "./behind.ts";

/** The least contrast large words are read at (WCAG 2.2, 1.4.3). */
const READ = 3;

const drawnAs = (said: string, w: WordsOn): string =>
  /^[0-9A-F]{6}$/iu.test(said) ? said : drawColor({ slot: said as ColorRef, mods: [] }, w.theme).rgb;

function suited(f: DeckFlag, w: WordsOn): DeckFlag[] {
  const { rgb } = w.on;
  if (rgb === null || f.flag !== "departs" || f.departure.kind !== "look_differs") return [f];
  const diffs = f.departure.diffs.filter((d) => d.prop !== "color" || contrast(drawnAs(d.classValue, w), rgb) >= READ);
  return diffs.length === 0 ? [] : [{ ...f, departure: { ...f.departure, diffs } }];
}

/** A piece's ⚑ and its paragraphs' without the colours that suit what its words are on, `w`. */
export function coloursSuited(v: PieceView, w: WordsOn | undefined): Pick<PieceView, "flags" | "units"> {
  if (w === undefined) return { flags: v.flags, units: v.units };
  const at = <T extends PieceView | ParagraphView>(x: T): T => ({ ...x, flags: x.flags.flatMap((f) => suited(f, w)) });
  return { flags: at(v).flags, units: v.units.map((u) => ({ ...u, paragraphs: u.paragraphs.map(at) })) };
}
