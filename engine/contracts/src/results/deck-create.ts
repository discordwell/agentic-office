// doc.create's result for a deck as the model reads it: what was made and that it is new, the deck as a read shows it,
// every layout with its placeholders and the title slide with its three empty ones, then the first write as one call,
// the title filled. The call names the new deck, so it applies where the session holds another deck too. The read's own
// END line gives way to the END line of the create, which gives the base.
import type { CallRenderer } from "@agentic-office/tools";
import type { DeckViewSwitches } from "../deck/projection.ts";
import { renderDeckProjection } from "../deck-view/read.ts";
import type { DeckCreateOutput } from "../tools/create.ts";

/** About the most one result holds. */
const BUDGET = 16_000;

export function renderDeckCreated(
  out: DeckCreateOutput,
  arm: DeckViewSwitches,
  render: CallRenderer,
): string {
  const read = renderDeckProjection(out.read, arm, BUDGET, render).split("\n").slice(0, -1);
  const title = out.read.slides[0]?.pieces.find((p) => p.placeholder === "title")?.anchor;
  if (title === undefined) throw new Error(`${out.doc}: the new deck's first slide shows no title`);
  const call = render.call("doc.insert", {
    doc: out.doc,
    base: out.draft,
    anchor: title,
    where: "end",
    blocks: [{ text: "…" }],
  });
  return [
    `CREATED doc.create · "${out.doc}" · a new deck · draft ${out.draft}`,
    "the file is new: slide 1 is a title slide whose kicker, title and subtitle are empty, and your edits are kept at once",
    ...read,
    `next: ${call}, with the deck's title; then the kicker and the subtitle the same way, and ${render.name("deck.slides")} with "add" and "fill" for each slide after it`,
    `END created · draft ${out.draft} · use base ${out.draft} for your first write`,
  ].join("\n");
}
