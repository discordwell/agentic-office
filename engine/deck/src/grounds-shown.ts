// The colours the words of a deck's placeholders stand on with no fill set on the slide, for a line that is to say what a
// new slide's words will be on before it is drawn.
import { drawColor, matchPlaceholder } from "@agentic-office/service/core/pml";
import { under, type BehindCtx, type WordsOn } from "./behind.ts";

/** The plain colour the words of each placeholder of a layout are on, on a slide that draws nothing: no picture is read. */
function onLayouts(c: BehindCtx): (readonly [string, string | null])[] {
  const plain = { ...c, pixels: () => null };
  return c.deck.masters.flatMap((m) =>
    m.layouts.flatMap((l) => {
      const slide = { part: l.part, layout: l.part, master: m.part, showMasterShapes: true };
      const colors = { theme: m.theme.colors, map: l.clrMapOvr ?? m.clrMap };
      return l.placeholders.map((p) => {
        const box = p.box ?? matchPlaceholder(l, m, p).master?.box ?? null;
        const fill = typeof p.fill === "object" ? drawColor(p.fill, colors).rgb : null;
        return [p.name, fill ?? (box === null ? null : under(plain, slide, [], 0, box, colors).rgb)] as const;
      });
    }),
  );
}

/**
 * The colours the words of the deck's placeholders are on with no fill set on the slide, by the placeholder's name: on
 * its slides and on its layouts.
 */
export function groundsShown(
  c: BehindCtx,
  slides: Iterable<readonly [string | null, WordsOn | undefined]>,
): Record<string, string[]> {
  const out: Record<string, string[]> = {};
  const add = (name: string | null, rgb: string | null): void => {
    if (name === null || rgb === null) return;
    const had = (out[name] ??= []);
    if (!had.includes(rgb)) had.push(rgb);
  };
  for (const [name, w] of slides) add(name, w === undefined || w.filled ? null : w.on.rgb);
  for (const [name, rgb] of onLayouts(c)) add(name, rgb);
  return out;
}
