// A slide's pieces that its new layout has no place for: each stays where it stands with the look it had, and the
// receipt's line of the layout names it, read from the file the save made.
import { parseSlide, type SlideDoc } from "@agentic-office/service/ao/deck";
import type { Change } from "./change.ts";
import { knownOf, type DeckBase, type Layout } from "./folder.ts";
import type { Sent } from "./send.ts";

const placeOf = (label: string): string => label.split(" · ")[0] ?? "";

/** The slide's file of `base`, as read. */
function slideIn(base: DeckBase, anchor: string): SlideDoc | null {
  const file = base.slides.find((s) => s.anchor === anchor)?.file;
  return file === undefined ? null : parseSlide(base.files[file] ?? "", knownOf(base), base.layouts);
}

function stayed(c: Change, base: DeckBase, now: DeckBase): string | null {
  const { layout: anchor, to } = c.op;
  if (typeof anchor !== "string" || typeof to !== "string") return null;
  const had = base.layouts[base.slides.find((s) => s.anchor === anchor)?.layout ?? ""] ?? [];
  const has = now.layouts[to] ?? [];
  const names = (slideIn(now, anchor)?.pieces ?? []).flatMap((p) => {
    const place = placeOf(p.label);
    return p.anchor !== null && had.includes(place) && !has.includes(place) ? [`{${p.anchor}} ${place}`] : [];
  });
  if (names.length === 0) return null;
  const [stays, them] = names.length === 1 ? ["stays where it stood, with the look it", "it"] : ["stay where they stood, with the look they", "them"];
  return `${names.join(", ")} ${stays} had: this layout has no place for ${them}`;
}

/** The written changes, each new layout of a slide saying which of its pieces the layout has no place for. */
export const withStays = (sent: Sent, base: DeckBase, layout: Layout): Sent => ({
  ...sent,
  written: sent.written.map((c) => {
    const then = stayed(c, base, layout.base);
    return then === null ? c : { ...c, then: c.then === undefined ? then : `${c.then}; ${then}` };
  }),
});
