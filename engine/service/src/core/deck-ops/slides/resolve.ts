// What a slide op names: a slide by its anchor, whose `expect` is its title text or "untitled", folded and
// case-blind, the whole title or a prefix of three words; and a layout by its name, among the layouts of one master.
// A mismatch lists the deck's other slides whose titles hold `expect`.
import type { AnchorCandidate, RefusalReason } from "@agentic-office/contracts";
import { closestMiss, foldMap } from "@agentic-office/contracts/fold";
import type { AnchorId } from "@agentic-office/types";
import type { BoundDeck } from "../../anchors/deck-bind.ts";
import { titleText } from "../../deck-refs/app-props.ts";
import { labelMatch } from "../../deck-write/expect.ts";
import { kindOf, no, ok, unitAt, type Resolved } from "../../deck-write/units.ts";
import type { LayoutModel, MasterModel, SlideModel } from "../../pml/index.ts";

export const UNTITLED_EXPECT = "untitled";

export interface SlideAt {
  readonly anchor: AnchorId;
  readonly slide: SlideModel;
  /** Its index in presentation order, from 0. */
  readonly index: number;
}

/** The text a slide's `expect` is matched against: its title, or "untitled". */
export const slideLabel = (s: SlideModel): string => titleText(s) ?? UNTITLED_EXPECT;

function elsewhere(bound: BoundDeck, expect: string, not: AnchorId): AnchorCandidate[] {
  return bound.deck.slides.flatMap((s) => {
    const a = bound.anchorOf(s.key, "slide", []);
    const label = slideLabel(s);
    return a === null || a === not || !labelMatch(label, expect)
      ? []
      : [{ anchor: a, text: label, why: "same_text" as const }];
  });
}

/** The slide an anchor names, its `expect` matched; wrong_unit for any other unit. */
export function slideAt(
  bound: BoundDeck,
  anchor: AnchorId,
  expect: string | null,
): Resolved<SlideAt> {
  const r = unitAt(bound, anchor);
  if (!r.ok) return r;
  const u = r.value;
  if (u.kind !== "slide")
    return no({
      code: "wrong_unit",
      anchor,
      is: kindOf(u),
      wants: "a slide",
      tool: null,
      suggestion: null,
    });
  const label = slideLabel(u.slide);
  if (expect === null || labelMatch(label, expect))
    return ok({ anchor, slide: u.slide, index: u.index });
  return no({
    code: "expected_text_mismatch",
    anchor,
    expect,
    blockText: label,
    closest: closestMiss(label, expect),
    elsewhere: elsewhere(bound, expect, anchor),
  });
}

const fold = (s: string): string => foldMap(s).folded.replace(/\s+/gu, " ").trim().toLowerCase();

/** A layout of the master by its name, folded and case-blind, as PowerPoint shows it. */
export function layoutNamed(master: MasterModel, name: string): LayoutModel | null {
  return master.layouts.find((l) => fold(l.name) === fold(name)) ?? null;
}

/** layout_not_found: the master's layout names, then each other master that has a layout of the name sent. */
export function layoutNotFound(
  masters: readonly MasterModel[],
  master: MasterModel,
  name: string,
): RefusalReason {
  const others = masters.flatMap((m) =>
    m === master || layoutNamed(m, name) === null ? [] : [`${name} (master "${m.label}")`],
  );
  return {
    code: "layout_not_found",
    layout: name,
    candidates: [...master.layouts.map((l) => l.name), ...others],
  };
}

/** A master by its label, as the deck's header prints it. */
export function masterLabelled(masters: readonly MasterModel[], label: string): MasterModel | null {
  return masters.find((m) => fold(m.label) === fold(label)) ?? null;
}

export function invalid(path: string, problem: string, expected: string): RefusalReason {
  return { code: "invalid_input", issues: [{ path, problem, expected, didYouMean: null }] };
}
