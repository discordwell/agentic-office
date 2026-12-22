// The footer, date and number of a deck in another's look, readable: many decks set them in a grey so light, or in the
// colour of the band they lie on, that no one reads them. Each such place on a layout takes its own colour moved towards
// the text colour that reads there, as far as it needs and no further, so the slides look as the old ones did.
import type { PartName } from "@agentic-office/types";
import type { PartPlan } from "../deck-write/parts.ts";
import { contrast } from "../checks/sheet-look.ts";
import { behind, LEAST } from "../deck-ops/slides/footer-ink.ts";
import { drawColor, masterMatch, type ColorContext, type DeckModel, type MasterModel, type PlaceholderModel } from "../pml/index.ts";

const FEET: ReadonlySet<string> = new Set(["ftr", "dt", "sldNum"]);
const STEPS = 10;

const channels = (rgb: string): number[] => [0, 2, 4].map((k) => Number.parseInt(rgb.slice(k, k + 2), 16));
const mixed = (a: string, b: string, by: number): string =>
  channels(a).map((v, k) => Math.round(v + ((channels(b)[k] ?? 0) - v) * by).toString(16).padStart(2, "0")).join("").toUpperCase();

/** The colour nearest `own` that reads on `ground`, on the way to black or white, whichever reads better there. */
function readable(own: string, ground: string): string {
  const pole = contrast("FFFFFF", ground) > contrast("000000", ground) ? "FFFFFF" : "000000";
  for (let k = 1; k <= STEPS; k++) {
    const rgb = mixed(own, pole, k / STEPS);
    if (contrast(rgb, ground) >= LEAST) return rgb;
  }
  return pole;
}

/** The place's markup with its first level's words in `rgb`. */
function inked(xml: string, rgb: string): string {
  const fill = `<a:solidFill><a:srgbClr val="${rgb}"/></a:solidFill>`;
  const run = `<a:defRPr>${fill}</a:defRPr>`;
  const own = /(<a:lvl1pPr\b[^>]*?)(?:\/>|>([\s\S]*?)<\/a:lvl1pPr>)/u.exec(xml);
  if (own === null)
    return /<a:lstStyle\s*\/>/u.test(xml)
      ? xml.replace(/<a:lstStyle\s*\/>/u, `<a:lstStyle><a:lvl1pPr>${run}</a:lvl1pPr></a:lstStyle>`)
      : xml.replace(/<a:lstStyle>/u, `<a:lstStyle><a:lvl1pPr>${run}</a:lvl1pPr>`);
  const [whole, open = "", inner = ""] = own;
  const def = /(<a:defRPr\b[^>]*?)(?:\/>|>([\s\S]*?)<\/a:defRPr>)/u.exec(inner);
  if (def === null) return xml.replace(whole, `${open}>${inner}${run}</a:lvl1pPr>`);
  const line = /<a:ln\b(?:[^>]*\/>|[\s\S]*?<\/a:ln>)/u.exec(def[2] ?? "")?.[0] ?? "";
  const rest = (def[2] ?? "").replace(line, "").replace(/<a:(solidFill|gradFill|noFill|pattFill|blipFill)\b(?:[^>]*\/>|[\s\S]*?<\/a:\1>)/u, "");
  return xml.replace(whole, `${open}>${inner.replace(def[0], `${def[1] ?? ""}>${line}${fill}${rest}</a:defRPr>`)}</a:lvl1pPr>`);
}

type Layers = Parameters<typeof behind>[1];

/** Gives every footer, date and number place of the deck's masters and layouts that does not read a colour that does. */
export function readableFeet(plan: PartPlan, deck: DeckModel): void {
  const mend = (m: MasterModel, c: ColorContext, layers: Layers, part: PartName, places: readonly PlaceholderModel[]): void => {
    const t = plan.tokens(part);
    for (const ph of places.filter((p) => FEET.has(p.type))) {
      const over = masterMatch(m, ph.type);
      const box = ph.box ?? over?.box ?? null;
      const ground = box === null ? null : behind(box, layers, c);
      const color = ph.lstStyle?.get(1)?.defRun?.color ?? over?.lstStyle?.get(1)?.defRun?.color;
      const own = drawColor(color ?? { slot: "tx1", mods: [] }, c).rgb;
      if (ground === null || contrast(own, ground) >= LEAST) continue;
      const { from, to } = ph.src;
      plan.splice(part, { from, to, text: inked(t.source.slice(from, to), readable(own, ground)) });
    }
  };
  for (const m of deck.masters) {
    const its = { shapes: m.shapes, t: plan.tokens(m.part) };
    mend(m, { theme: m.theme.colors, map: m.clrMap }, [its], m.part, m.placeholders);
    for (const l of m.layouts) {
      const layers = [{ shapes: l.shapes, t: plan.tokens(l.part) }, { ...its, shapes: l.showMasterShapes ? m.shapes : [] }];
      mend(m, { theme: m.theme.colors, map: l.clrMapOvr ?? m.clrMap }, layers, l.part, l.placeholders);
    }
  }
}
