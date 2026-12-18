// The new lists of one batch, each with ids of its own. set_list's kind on paragraphs that follow one another, with only
// list items between them, makes one list, so the paragraphs of one call make one list; a paragraph between them that is
// no list item parts them, and the list after it numbers from its own first number. In one part, each kind and typed
// form is a list of its own, as a bulleted level under a numbered one is. Every new list of the batch is planned with
// the same first ids (styles/lists.ts newList), which this moves apart.
import type { BoundStory } from "../anchors/bind.ts";
import type { NewList } from "../styles/lists.ts";
import type { FormatPlan } from "./format-plan.ts";
import type { Plan } from "./plan.ts";

interface Made {
  readonly i: number;
  readonly p: FormatPlan;
  readonly l: NewList;
}

const keyOf = (l: NewList): string =>
  JSON.stringify([l.kind, l.numbers ?? null, ...(l.outline === undefined ? [] : [l.outline])]);
const newOf = (p: Plan): NewList | undefined =>
  p.k === "format" ? p.defines?.find((d): d is NewList => d.k === "list") : undefined;

/** Only list items stand between the two paragraphs. */
function together(a: Made, b: Made): boolean {
  const blocks = b.p.target.story.story.blocks;
  for (let k = a.p.target.index + 1; k < b.p.target.index; k++) {
    const x = blocks[k];
    if (x === undefined || x.body.k !== "text" || x.body.list === null) return false;
  }
  return true;
}

/** The plan with its new list `k` lists above the batch's first: numId and abstract, each `k` higher. */
function moved(m: Made, k: number): FormatPlan {
  const { p, l } = m;
  const list: NewList = {
    ...l,
    numId: l.numId + k,
    ...(l.from?.how === "reuse" ? {} : { abstract: String(Number(l.abstract) + k) }),
  };
  const num = p.paragraph?.num;
  const shown = p.declared.list;
  return {
    ...p,
    paragraph:
      p.paragraph === null || num === undefined || num === null
        ? p.paragraph
        : { ...p.paragraph, num: { ...num, numId: list.numId } },
    declared:
      shown === undefined || shown === null
        ? p.declared
        : { ...p.declared, list: { ...shown, listId: list.numId } },
    defines: (p.defines ?? []).map((d) => (d === l ? list : d)),
  };
}

/** The batch's plans with each new list's ids its own. */
export function listsApart(plans: readonly Plan[]): Plan[] {
  const stories = new Map<BoundStory, Made[]>();
  plans.forEach((p, i) => {
    const l = newOf(p);
    if (p.k !== "format" || l === undefined) return;
    stories.set(p.target.story, [...(stories.get(p.target.story) ?? []), { i, p, l }]);
  });
  const ordinal = new Map<number, number>();
  let next = 0;
  for (const made of stories.values()) {
    const sorted = [...made].sort((a, b) => a.p.target.index - b.p.target.index);
    let part = new Map<string, number>();
    sorted.forEach((m, j) => {
      const before = sorted[j - 1];
      if (before !== undefined && !together(before, m)) part = new Map();
      const k = part.get(keyOf(m.l)) ?? next++;
      part.set(keyOf(m.l), k);
      ordinal.set(m.i, k);
    });
  }
  return plans.map((p, i) => {
    const [k, l] = [ordinal.get(i) ?? 0, newOf(p)];
    return k === 0 || p.k !== "format" || l === undefined ? p : moved({ i, p, l }, k);
  });
}
