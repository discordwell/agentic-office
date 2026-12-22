// The colour of a slide's date, footer and number on another layout. A slide's own carry the look of the layout they
// were made on in their runs, so one carried to a new slide or kept through a layout change stood in the old layout's
// colour: a dark grey on a dark closing slide. Where a run has the colour its old layout's place gives, it takes the
// new one's; a colour of the slide's own stays.
import type { PartPlan } from "../../deck-write/parts.ts";
import type { LayoutModel, MasterModel } from "../../pml/index.ts";
import type { XmlSplice } from "../../xml/patch.ts";
import type { XmlTokens } from "../../xml/tokenize.ts";
import { placeFrom } from "./footers.ts";
import { firstLevel, FOOTERS } from "./new-slide.ts";

/** The colour a run has from its old layout, as XML, and the one it takes. */
export interface Recolour {
  readonly was: string;
  readonly now: string;
}

/** The colour the layout's place of the type gives its words, or its master's where it states none; "" for neither. */
function placeColour(plan: PartPlan, master: MasterModel, layout: LayoutModel, type: string): string {
  const ph = layout.placeholders.find((p) => p.type === type);
  if (ph === undefined) return "";
  const own = firstLevel(plan.tokens(layout.part), ph).fill;
  const from = placeFrom(plan, master, type);
  return own !== "" || from === null ? own : firstLevel(from.t, from.ph).fill;
}

/** What the words of a footer placeholder of the type change in colour from one layout to another; null for nothing. */
export function recolour(
  plan: PartPlan,
  master: MasterModel,
  [from, to]: readonly [LayoutModel | undefined, LayoutModel],
  type: string | undefined,
): Recolour | null {
  if (from === undefined || from === to || type === undefined || !FOOTERS.has(type)) return null;
  const [was, now] = [from, to].map((l) => placeColour(plan, master, l, type));
  return was === undefined || now === undefined || was === "" || now === "" || was === now ? null : { was, now };
}

/** The splices that recolour what `from` to `to` of a part holds. */
export function recoloured(t: XmlTokens, span: { readonly from: number; readonly to: number }, c: Recolour): XmlSplice[] {
  const out: XmlSplice[] = [];
  for (let at = t.source.indexOf(c.was, span.from); at >= 0 && at < span.to; at = t.source.indexOf(c.was, at + 1))
    out.push({ from: at, to: at + c.was.length, text: c.now });
  return out;
}
