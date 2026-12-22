// A composed block of Hebrew or Arabic words is read from its right: its first card stands there, each card's icon and
// stripe are on the other side of its words, and its arrows point left. The block keeps its place; its words get their
// direction with every other new line's (../../directions.ts).
import type { Box, Emu } from "@agentic-office/types";
import { runsToLeft } from "../../../styles/direction.ts";
import { standsFromLeft } from "../../directions.ts";
import type { DeckWork } from "../../work.ts";
import type { Laid } from "../line-up.ts";
import type { Item } from "../told.ts";
import type { FrameAt } from "./frames.ts";

type Placed = Laid & { readonly frames: readonly FrameAt[] };

/** An item at `box`, its insets changed over with its sides, an arrow turned round. */
function turned({ sp: _, ...item }: Item, box: Box): Item {
  const xml = item.xml
    .replace(/(<(?:\w+:)?off x=")-?\d+/u, `$1${box.x}`)
    .replaceAll(/ ([lr])Ins="/gu, (_all, side: string) => ` ${side === "l" ? "r" : "l"}Ins="`)
    .replace(/<(?:\w+:)?xfrm/u, (tag) => (item.label === "arrow" ? `${tag} flipH="1"` : tag));
  return { ...item, box, xml };
}

/** The block as it is drawn for its words: from the right where they run so and the deck's own do not all stand from the left. */
export function asRead<T extends Placed>(w: DeckWork, laid: T): T {
  const words = laid.items.flatMap((i) => i.texts).join(" ");
  if (runsToLeft(words) !== true || standsFromLeft(w.state.deck)) return laid;
  const boxes = [...laid.items, ...laid.frames].map((i) => i.box);
  const edges = Math.min(...boxes.map((b) => b.x)) + Math.max(...boxes.map((b) => b.x + b.w));
  const over = <B extends Box>(b: B): B => ({ ...b, x: Math.round(edges - b.x - b.w) as Emu });
  return {
    ...laid,
    items: laid.items.map((i) => turned(i, over(i.box))),
    frames: laid.frames.map((f) => ({ ...f, box: over(f.box) })),
  };
}
