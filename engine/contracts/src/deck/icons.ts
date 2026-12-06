// deck.read with `icons`: the names of the Lucide icons a deck.shapes piece can draw that best match the words sent,
// best first, and the text the model reads.
import { z } from "zod";
import type { Schema } from "@agentic-office/tools";

export interface DeckIconsOutput {
  readonly doc: string;
  readonly query: string;
  readonly names: readonly string[];
}
export const DeckIconsOutputSchema: Schema<DeckIconsOutput> = z.strictObject({
  doc: z.string(),
  query: z.string(),
  names: z.array(z.string()),
});

/** The most names one search gives. */
export const ICONS_LIMIT = 24;

export function renderDeckIcons(out: DeckIconsOutput): string {
  const found =
    out.names.length === 0
      ? `ICONS for "${out.query}": none match; try another word, such as what the icon shows`
      : `ICONS for "${out.query}": ${out.names.join(", ")}`;
  return `${found}\nA piece's "icon" takes any of these names.\nEND complete`;
}
