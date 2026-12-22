// A slide's file names its layout by the layout's name alone, so in a new deck no two layouts share one: a form made
// from the other deck's slides keeps its name, and of the other deck's own layouts each later one of a name taken gets
// the next number, "Title Slide 2". PowerPoint tells two of one name apart by the master they hang under.
import { setAttribute } from "../deck-refs/xml-edits.ts";
import type { PartPlan } from "../deck-write/parts.ts";
import type { LayoutModel } from "../pml/index.ts";
import { kid, P } from "../pml/xml.ts";

const same = (name: string): string => name.normalize("NFKC").replace(/\s+/gu, " ").trim().toLowerCase();

/** The deck's own layouts that stay, each under a name that neither a form made nor another of them has. */
export function namedApart(plan: PartPlan, stay: readonly LayoutModel[], made: Iterable<string>): void {
  const taken = new Set([...made].map(same));
  for (const l of stay) {
    const base = l.name.trim() === "" ? "Layout" : l.name;
    let name = base;
    for (let n = 2; taken.has(same(name)); n += 1) name = `${base} ${n}`;
    taken.add(same(name));
    if (name === l.name) continue;
    const t = plan.tokens(l.part);
    const el = kid(t, t.root, "cSld", P);
    if (el !== undefined) plan.splice(l.part, setAttribute(t, el, "name", name));
  }
}
