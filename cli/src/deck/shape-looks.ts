// The deck's own look of a shape of words, for a new one on a slide that shows none to copy (new-shape.ts): the colours,
// outline and text size that most of its shapes of that name have, else most of all its shapes, where two or more have
// them alike. A look one shape has alone is a slide's own, and no deck's.
import { allPieces, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { contrast } from "@agentic-office/service/core/checks";
import { presetNamed } from "@agentic-office/service/core/pieces";
import { WORDS_ON } from "./diff-colours.ts";
import { themesOf } from "./diff-theme.ts";
import { isWrittenOn } from "./facts.ts";
import { nameOf } from "./kinds.ts";

export interface ShapeLooks {
  /** The facts a new shape of a name takes from the deck's own; none where no two of them are alike. */
  readonly of: (name: string) => readonly string[];
  /** The theme's dark or light colour, by its slot, whichever reads on a fill; null for a fill the theme does not say. */
  readonly inkOn: (fill: string) => string | null;
  /** The bullet or number the deck draws before a line, by its anchor. */
  readonly bullets: ReadonlyMap<string, string>;
}

/** `theme`: theme.md, whose first colours line names each slot's colour. */
function inkOn(fill: string, theme: string): string | null {
  const colours = themesOf(theme)[0]?.colours;
  const slot = { tx1: "dk1", bg1: "lt1", tx2: "dk2", bg2: "lt2" }[fill] ?? fill;
  const hex = (s: string): string | undefined => (/^[0-9A-Fa-f]{6}$/u.test(s) ? s : colours?.get(s)?.replace("#", ""));
  const [under, dark, light] = [hex(slot), hex("dk1"), hex("lt1")];
  if (under === undefined || dark === undefined || light === undefined) return null;
  return contrast(light, under) > contrast(dark, under) ? "lt1" : "dk1";
}

const holdsWords = (p: PieceNode): boolean => (p.text ?? "") !== "" || p.paras.some((x) => x.text !== "");

/** What a new shape takes of one: what a save writes but its link and how its own words are set. */
const lookOf = (p: PieceNode, usual: string | null): string[] => {
  const facts = p.facts.filter((f) => isWrittenOn(f, p) && /^(?:text \d|words |outline |no outline$)/u.test(f));
  return usual === null || facts.some((f) => WORDS_ON.test(f)) ? facts : [...facts, usual];
};

/** The look two or more of these have alike, the most common first; none where each has its own. */
function shared(looks: readonly (readonly string[])[]): readonly string[] {
  const by = [...Map.groupBy(looks, (l) => l.join(" · ")).values()].sort((a, b) => b.length - a.length);
  return (by[0]?.length ?? 0) < 2 ? [] : (by[0]?.[0] ?? []);
}

/** `usual`: the colours of the deck's shapes whose lines name none, `words X on Y`; null where that is no fill. */
export function shapeLooks(
  docs: readonly SlideDoc[],
  usual: string | null,
  theme: string,
  bullets: ShapeLooks["bullets"],
): ShapeLooks {
  const found = docs
    .flatMap((d) => allPieces(d.pieces))
    .filter((p) => p.anchor !== null && holdsWords(p) && presetNamed(nameOf(p)) !== null)
    .map((p) => ({ name: nameOf(p), look: lookOf(p, usual) }));
  return {
    of: (name) => {
      const own = found.filter((x) => x.name === name);
      return shared((own.length > 0 ? own : found).map((x) => x.look));
    },
    inkOn: (fill) => inkOn(fill, theme),
    bullets,
  };
}
