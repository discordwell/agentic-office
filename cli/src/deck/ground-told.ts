// A background's receipt line with what the save did beside it: the words of the slide's title, places and number that
// state no colour, put in the colour that reads on it, or back in their layout's.
import { groundSays } from "@agentic-office/service/core/deck-ops/slides";
import type { Change } from "@agentic-office/deck/change";
import type { Sent } from "@agentic-office/deck/send";

/** The written changes, each background's saying which of its slide's places it wrote in another colour. */
export function groundsTold(sent: Sent): Change[] {
  const said = sent.applied.flatMap((a) => a.said);
  return sent.written.map((c) => {
    if (c.tool !== "deck.slides" || !("background" in c.op)) return c;
    const head = groundSays((c.after === null ? c.slide : sent.made.get(c.after)) ?? "");
    const then = said.findLast((s) => s.startsWith(head))?.slice(head.length);
    return then === undefined ? c : { ...c, then };
  });
}
