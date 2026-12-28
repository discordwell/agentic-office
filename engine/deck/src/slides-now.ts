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

const HEAD = /^#\s*\{([a-z0-9]+)\}/u;

/** A file named as a copy, as a file manager or `change` names one. */
const COPY = /[- ]copy(?: ?\d+)?\.md$/u;

/**
 * Each slide's own file among those whose head names it, by its anchor: the one of its name, else the first that is not
 * named as a copy, else the first; the others copy it.
 */
export function fileOfEach(base: DeckBase, files: ReadonlyMap<string, string>): ReadonlyMap<string, string> {
  const out = new Map<string, string>();
  for (const file of [...files.keys()].filter((f) => f.startsWith("slides/")).sort()) {
    const text = files.get(file) ?? "";
    // One emptied stays its slide's.
    const slide = base.slides.find((s) => (text.trim() === "" ? s.file === file : s.anchor === HEAD.exec(text)?.[1]));
    if (slide === undefined) continue;
    const had = out.get(slide.anchor);
    if (had === undefined || slide.file === file || (had !== slide.file && COPY.test(had) && !COPY.test(file))) out.set(slide.anchor, file);
  }
  return out;
}

/**
 * The base with the text of a slide under every name that a file of it has now, so that only the lines somebody wrote in
 * a slide's file moved or copied under another name count as typed there.
 */
export function withNames(base: DeckBase, files: ReadonlyMap<string, string>): DeckBase {
  const more = [...files].flatMap(([file, text]) => {
    if (!file.startsWith("slides/") || base.files[file] !== undefined) return [];
    const was = base.slides.find((s) => s.anchor === HEAD.exec(text)?.[1]);
    return was === undefined ? [] : [[file, base.files[was.file] ?? ""] as const];
  });
  return more.length === 0 ? base : { ...base, files: { ...base.files, ...Object.fromEntries(more) } };
}

/**
 * The slide files now, in name order, each with the base slide its head names; `copies`: those a pass before copied;
 * `onlyAsked`: a place left empty stays.
 */
export function slidesNow(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
  refused: ReadonlyMap<string, string>,
  problems: Problem[],
  copies: ReadonlySet<string> = new Set(),
  onlyAsked = false,
): Now[] {
  const known = knownOf(base, files.get("deck.md"), files);
  const byAnchor = new Map(base.slides.map((s) => [s.anchor, s] as const));
  const own = fileOfEach(base, files);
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
      const doc = parseSlide(base.files[file] ?? "", known, base.layouts);
      out.push({ file, doc, slide: was, copyOf: null, refused: true });
      continue;
    }
    const read = parseSlide(text, known, base.layouts);
    const a = read.head?.anchor ?? null;
    const slide = a === null ? null : (byAnchor.get(a) ?? null);
    // The slide's number, date or footer written again with no anchor is its own (placeholders.ts comesBack).
    const before = slide === null ? null : parseSlide(base.files[slide.file] ?? "", known);
    const back = before === null ? text : comesBack(text, read, before, base.footers);
    const typed = back === text ? read : parseSlide(back, known, base.layouts);
    // Any other file of one slide is a copy of it (copy.ts).
    const copy = slide !== null && (own.get(slide.anchor) ?? file) !== file;
    const doc = before === null || copy || onlyAsked ? typed : withoutBlank(before, typed, base.layouts[slide?.layout ?? ""] ?? [], copies.has(file));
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
    out.push({
      file,
      // A file refused whole changes nothing of its slide's head either.
      doc: mixed === undefined || before === null ? doc : { ...doc, head: before.head },
      slide: copy ? null : slide,
      copyOf: copy ? slide : null,
      refused: mixed !== undefined,
    });
  }
  return out;
}
