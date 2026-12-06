// deck.read's filters: which slides a read lists and which it prints whole. `slides` takes numbers in this draft,
// ranges and slide anchors, "4", "2-5", "2,4" or "{s4c3ab}"; `usesLayout` names a layout as the header lists it,
// and the read lists only the slides on it, the blast radius of a shared change; `layouts` and `usesLayout` print
// no whole slide.
import type { DeckReadInput, InputIssue, RefusalReason } from "@agentic-office/contracts";
import { checkAnchor } from "@agentic-office/types";
import type { BoundDeck } from "../anchors/deck-bind.ts";
import type { DeckModel } from "../pml/index.ts";

export type DeckReadRefusal = Extract<
  RefusalReason,
  { code: "invalid_input" | "layout_not_found" }
>;
export type Picked =
  | {
      readonly ok: true;
      /** Slide indexes the read lists, from 0. */
      readonly lines: readonly number[];
      /** Slide indexes it prints whole, in order. */
      readonly slides: readonly number[];
    }
  | { readonly ok: false; readonly reason: DeckReadRefusal };

/** "2-5", "2,4,6-9": runs of consecutive numbers as ranges. */
export function slidesText(numbers: readonly number[]): string {
  const out: string[] = [];
  for (let i = 0; i < numbers.length; i++) {
    const from = numbers[i] ?? 0;
    let to = from;
    while (numbers[i + 1] === to + 1) {
      to++;
      i++;
    }
    out.push(from === to ? String(from) : `${from}-${to}`);
  }
  return out.join(",");
}

const issue = (
  problem: string,
  expected: string,
  didYouMean: string | null = null,
): InputIssue => ({
  path: "slides",
  problem,
  expected,
  didYouMean,
});

function parseSlides(deck: DeckModel, bound: BoundDeck, text: string): number[] | InputIssue {
  const n = deck.slides.length;
  const out: number[] = [];
  for (const raw of text
    .split(",")
    .map((x) => x.trim())
    .filter((x) => x !== "")) {
    const range = /^(\d+)\s*-\s*(\d+)$/u.exec(raw);
    const one = /^\d+$/u.test(raw) ? Number(raw) : null;
    if (range !== null || one !== null) {
      const from = one ?? Number(range?.[1]);
      const to = one ?? Number(range?.[2]);
      if (from < 1 || to > n || from > to)
        return issue(
          `"${raw}" is not a range of this draft's ${n} slides`,
          `numbers from 1 to ${n}`,
        );
      for (let k = from; k <= to; k++) out.push(k - 1);
      continue;
    }
    const parsed = checkAnchor(raw);
    const node = parsed.ok ? bound.nodeOf(parsed.anchor) : null;
    if (node?.kind !== "slide")
      return issue(
        `"${raw}" is neither a slide number nor a slide's anchor`,
        "a number, a range or a slide anchor",
      );
    out.push(deck.slides.findIndex((s) => s.key === node.slide));
  }
  if (out.length === 0) return issue("names no slide", "a number, a range or a slide anchor");
  return [...new Set(out)].sort((a, b) => a - b);
}

export function pickSlides(deck: DeckModel, bound: BoundDeck, input: DeckReadInput): Picked {
  const all = deck.slides.map((_, i) => i);
  if (input.usesLayout !== undefined) {
    const want = input.usesLayout.trim().toLowerCase();
    const layouts = deck.masters.flatMap((m) => m.layouts);
    const hits = new Set<string>(
      layouts.filter((l) => l.name.toLowerCase() === want).map((l) => l.part),
    );
    if (hits.size === 0)
      return {
        ok: false,
        reason: {
          code: "layout_not_found",
          layout: input.usesLayout,
          candidates: [...new Set(layouts.map((l) => l.name))],
        },
      };
    return {
      ok: true,
      lines: all.filter((i) => hits.has(deck.slides[i]?.layout ?? "")),
      slides: [],
    };
  }
  if (input.layouts === true) return { ok: true, lines: all, slides: [] };
  if (input.slides === undefined) return { ok: true, lines: all, slides: all };
  const picked = parseSlides(deck, bound, input.slides);
  if (!Array.isArray(picked))
    return { ok: false, reason: { code: "invalid_input", issues: [picked] } };
  return { ok: true, lines: all, slides: picked };
}
