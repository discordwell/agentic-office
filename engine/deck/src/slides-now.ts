// The agent's slide files as the save reads them, in name order, which is the deck's: each with the slide its head line
// names, or a new slide's, or a second file of a slide, which is a copy of it (copy.ts).
import { parseSlide, type SlideDoc } from "@agentic-office/service/ao/deck";
import { withoutBlank } from "./blank-fields.ts";
import type { Problem } from "./change.ts";
import { knownOf, type DeckBase, type SlideBase } from "./folder.ts";
import { namedFor } from "./heads.ts";
import { comesBack } from "./placeholders.ts";
import { unitsOf } from "./waits.ts";

export interface Now {
  readonly file: string;
  readonly doc: SlideDoc;
  /** The base slide the file holds, or null for a new slide. */
  readonly slide: SlideBase | null;
  /** For a second file of a slide: the slide it copies. */
  readonly copyOf: SlideBase | null;
  /** No line of the file is written, as its refusal says, which holds every anchor in it. */
  readonly refused: boolean;
}

/** The slide files now, in name order, each with the base slide its head names; `copies`: those a pass before copied. */
export function slidesNow(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
  refused: ReadonlyMap<string, string>,
  problems: Problem[],
  copies: ReadonlySet<string> = new Set(),
): Now[] {
  const known = knownOf(base, files.get("deck.md"), files);
  const byAnchor = new Map(base.slides.map((s) => [s.anchor, s] as const));
  const seen = new Set<string>();
  const out: Now[] = [];
  for (const file of [...files.keys()].filter((f) => f.startsWith("slides/")).sort()) {
    const text = files.get(file) ?? "";
    const was = base.slides.find((s) => s.file === file);
    // A slide's file emptied but not deleted, as a script that opened it and failed leaves it: the slide stays as it was.
    if (text.trim() === "" && was !== undefined) {
      problems.push({
        at: { file, line: null },
        why: `the file is empty, so slide {${was.anchor}} stays as it was: to delete the slide, delete its file; else write its lines`,
      });
      seen.add(was.anchor);
      const doc = parseSlide(base.files[file] ?? "", known, base.layouts);
      out.push({ file, doc, slide: was, copyOf: null, refused: true });
      continue;
    }
    const read = parseSlide(text, known, base.layouts);
    const a = read.head?.anchor ?? null;
    const slide = a === null ? null : (byAnchor.get(a) ?? null);
    // The slide's number, date or footer written again with no anchor is its own (placeholders.ts comesBack).
    const own = slide === null ? null : parseSlide(base.files[slide.file] ?? "", known);
    const back = own === null ? text : comesBack(text, read, own, base.footers);
    const typed = back === text ? read : parseSlide(back, known, base.layouts);
    const doc = own === null || seen.has(a ?? "") ? typed : withoutBlank(own, typed, base.layouts[slide?.layout ?? ""] ?? [], copies.has(file));
    const mixed = refused.get(file);
    if (mixed !== undefined) {
      // A slide whose own file this is stays too (diff-deck.ts).
      const named = namedFor(base, file);
      problems.push({
        at: { file, line: null },
        why: mixed,
        holds: [...unitsOf(doc), ...(named === undefined ? [] : [named.anchor])],
      });
    }
    // A second file of one slide is a copy of it (copy.ts).
    const copy = a !== null && seen.has(a);
    if (a !== null) seen.add(a);
    out.push({
      file,
      // A file refused whole changes nothing of its slide's head either.
      doc: mixed === undefined || own === null ? doc : { ...doc, head: own.head },
      slide: copy ? null : slide,
      copyOf: copy ? slide : null,
      refused: mixed !== undefined,
    });
  }
  return out;
}
