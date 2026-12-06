// A departure as a deck result names it. One added or left as is reads as a read flags it, what the piece has
// against its class: "bold; class title is not bold". Only one fixed reads as each property moved: "font Arial →
// heading font, 40 → 36 pt".
import type { DeckDeparture } from "../deck/model-values.ts";
import { departureText as readText } from "../deck-view/words.ts";

function word(prop: string, value: string): string {
  if (prop === "face") return value.includes("font") ? value : `font ${value}`;
  if (prop === "sizePt") return `${value} pt`;
  if (prop === "color") return `colour ${value}`;
  if (prop === "bullet") return `bullet ${value}`;
  return value;
}

/** A departure added or left: "bold; class title is not bold", a read's words without its ⚑. */
export function departureText(d: DeckDeparture): string {
  return readText(d, []).replace(/^⚑ /u, "");
}

/** A departure fixed: "font Arial → heading font, 40 → 36 pt" for a look; a read's words for the rest. */
export function fixedText(d: DeckDeparture): string {
  if (d.kind !== "look_differs") return departureText(d);
  return d.diffs
    .map((x) =>
      x.prop === "sizePt"
        ? `${x.value} → ${x.classValue} pt`
        : `${word(x.prop, x.value)} → ${word(x.prop, x.classValue)}`,
    )
    .join(", ");
}
