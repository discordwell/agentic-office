// The section of a copied slide's file. Its head line names the section of the slide it was copied from, which its
// place may not have: copied among another section's slides, the slide is in that section, as a deck holds a section's
// slides together, and the receipt says so. It keeps the section it names beside a slide of it. One whose head line was
// given another section than its slide's asks for that one, as a new slide's does (sections.ts).
import { parseSlide } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { knownOf, type DeckBase } from "./folder.ts";
import { sectionNamed } from "./sections-listed.ts";

interface Headed {
  readonly file: string;
  readonly section: string | null;
  /** Whether the head line names it as the slide the file is a copy of has it. */
  readonly brought: boolean;
}

/** Each slide's file in order, with the section its head line names; a second file of one slide is a copy of it. */
function headsOf(base: DeckBase, files: ReadonlyMap<string, string>, refused: ReadonlySet<string>): Headed[] {
  const known = knownOf(base);
  const seen = new Set<string>();
  return [...files.keys()]
    .filter((f) => f.startsWith("slides/") && !refused.has(f))
    .sort()
    .map((file) => {
      const head = parseSlide((files.get(file) ?? "").split("\n")[0] ?? "", known, base.layouts).head;
      const [anchor, section] = [head?.anchor ?? null, head?.section ?? null];
      const of = anchor !== null && seen.has(anchor) ? base.slides.find((s) => s.anchor === anchor) : undefined;
      if (anchor !== null) seen.add(anchor);
      return { file, section, brought: section !== null && section === of?.section };
    });
}

/** The folder's files, each copied slide's head line with the section the copy stands in. */
export function copiedSections(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
  refused: ReadonlySet<string>,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const heads = headsOf(base, files, refused);
  const out = new Map(files);
  const noted: Noted[] = [];
  let before: string | null = null;
  for (const [i, { file, section, brought }] of heads.entries()) {
    const after = heads.slice(i + 1).find((x) => !x.brought && x.section !== null)?.section ?? null;
    const stands: string | null = before ?? after;
    if (brought && stands !== null && section !== before && section !== after) {
      out.set(file, sectionNamed(files.get(file) ?? "", () => stands));
      noted.push({
        at: { file, line: 1 },
        note: `the copy stands with the slides of section "${stands}" and is in that section, not in "${section ?? ""}" as the slide it copies`,
      });
      before = stands;
    } else before = section ?? before;
  }
  return { files: out, noted };
}
