// The sections holder: p14:sectionLst in presentation.xml lists each section's slides by their p:sldId ids, and while
// a section list exists every slide is in exactly one section. A slide deleted leaves its section, listed. A slide
// added, duplicated or moved joins the section of the slide before it where it lands, the first section when it lands
// at the start, or the section the op names, which must hold the slide before or the slide after that place, since a
// section is a run of slides in order (inferred from how PowerPoint shows sections).
import type { RefusalReason } from "@agentic-office/contracts";
import type { SlideKey } from "@agentic-office/types";
import type { DeckModel } from "../pml/index.ts";
import { attr, descendants, int, kid, kids, P14 } from "../pml/xml.ts";
import { elementRange } from "../xml/access.ts";
import type { XmlSplice } from "../xml/patch.ts";
import type { XmlTokens } from "../xml/tokenize.ts";
import { NO_EDITS, partTokens, type SlideHolder } from "./slide-holders.ts";
import { insertFirst, prefixed } from "./xml-edits.ts";

/** One section of the part: its p14:sldIdLst element and each entry's element and slide id. */
interface SectionEl {
  readonly name: string;
  readonly list: number | undefined;
  readonly entries: readonly { readonly el: number; readonly id: number }[];
}

function sectionEls(t: XmlTokens): SectionEl[] {
  const lst = descendants(t, t.root, "sectionLst", P14)[0];
  return (lst === undefined ? [] : kids(t, lst, "section", P14)).map((s) => {
    const list = kid(t, s, "sldIdLst", P14);
    const entries = (list === undefined ? [] : kids(t, list, "sldId", P14)).flatMap((el) => {
      const id = int(attr(t, el, "id"));
      return id === null ? [] : [{ el, id }];
    });
    return { name: attr(t, s, "name") ?? "", list, entries };
  });
}

/** The index of the section that holds the slide, or null. */
export function sectionIndexOf(deck: DeckModel, key: SlideKey): number | null {
  const i = deck.sections.findIndex((s) => s.slides.includes(key));
  return i < 0 ? null : i;
}

export const SECTIONS: SlideHolder = {
  kind: "sections",
  deleted(d) {
    const main = d.state.deck.part;
    const t = partTokens(d.state.doc, main);
    if (t === null) return NO_EDITS;
    const hits = sectionEls(t).flatMap((s) =>
      s.entries.filter((e) => e.id === d.slide.key).map((e) => ({ s, e })),
    );
    return {
      ok: true,
      edits: hits.map((h) => ({ part: main, edit: { remove: h.e.el } })),
      unrelate: [],
      removed: hits.map((h) => `slide ${d.number}'s place in section "${h.s.name}"`),
      changed: [],
    };
  },
};

/** `make`: a section the deck lacks, which the op then starts at the slide. */
type Landing =
  | { readonly ok: true; readonly section: number | null; readonly make?: string }
  | { readonly ok: false; readonly reason: RefusalReason };

function notBeside(deck: DeckModel, named: string, near: readonly (number | null)[]): Landing {
  const names = [
    ...new Set(near.flatMap((i) => (i === null ? [] : [deck.sections[i]?.name ?? ""]))),
  ];
  return {
    ok: false,
    reason: {
      code: "invalid_input",
      issues: [
        {
          path: "section",
          problem: `section "${named}" holds neither the slide before nor the slide after that place`,
          expected: `a section next to it: ${names.map((n) => `"${n}"`).join(" or ")}`,
          didYouMean: names[0] ?? null,
        },
      ],
    },
  };
}

/** The section a slide that lands between `prev` and `next` of the new order joins, or the refusal. */
export function landingSection(
  deck: DeckModel,
  prev: SlideKey | null,
  next: SlideKey | null,
  named: string | undefined,
): Landing {
  if (deck.sections.length === 0)
    return named === undefined
      ? { ok: true, section: null }
      : { ok: true, section: null, make: named };
  const before = prev === null ? null : sectionIndexOf(deck, prev);
  const after = next === null ? null : sectionIndexOf(deck, next);
  const beside = before ?? (prev === null ? 0 : (after ?? 0));
  if (named === undefined) return { ok: true, section: beside };
  const hit = deck.sections.findIndex((s) => s.name === named);
  if (hit < 0) return { ok: true, section: beside, make: named };
  return hit === before || hit === after
    ? { ok: true, section: hit }
    : notBeside(deck, named, [before, after]);
}

/**
 * The splices that take slide `key` out of the section that lists it, if one does, and put it in section `to`: right
 * after `prev` when that section lists it, else first. `to` null leaves it in none.
 */
export function sectionSplices(
  t: XmlTokens,
  key: SlideKey,
  to: number | null,
  prev: SlideKey | null,
): XmlSplice[] {
  const sections = sectionEls(t);
  const out: XmlSplice[] = [];
  for (const s of sections)
    for (const e of s.entries) if (e.id === key) out.push({ ...elementRange(t, e.el), text: "" });
  const target = to === null ? undefined : sections[to];
  if (target?.list === undefined) return out;
  const entry = `<${prefixed(t, target.list, "sldId")} id="${String(key)}"/>`;
  const after = target.entries.find((e) => e.id === prev);
  if (after === undefined) return [...out, insertFirst(t, target.list, entry)];
  const at = elementRange(t, after.el).to;
  return [...out, { from: at, to: at, text: entry }];
}
