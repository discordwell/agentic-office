// What a save changed where nobody touched a line, read off what the core's receipts prove: a block of such a place in
// other words or another form, and a header, a footer, the notes or the body with no line touched whose bytes differ. A
// receipt that left such a part out of what it proves unchanged told nobody, so it refuses the save instead. What
// follows from a line touched elsewhere is no such change: the number of a note or a reference, a style's look, a
// section's header, a note that goes with its mark, the bookmark a new link or reference leads to.
import type { Applied, ChangedUnit } from "@agentic-office/contracts";
import type { FolderBase, FolderProblem } from "@agentic-office/contracts/folder";
import type { AnchorId, StoryScope } from "@agentic-office/types";
import { keptWith } from "../../core/kept.ts";
import { blocksIn } from "../docx/diff/base.ts";
import type { Untouched } from "../docx/diff/index.ts";
import { problem } from "./problems.ts";

/** A block's words without its note marks and what its fields show, which a change elsewhere works out anew. */
const worded = (text: string): string =>
  text.replace(/⟦(?:fn|en) [^⟧]*⟧/gu, "").replace(/⟦field [^⟧]*⟧/gu, "⟦field⟧");

const isNotes = (scope: StoryScope | undefined): boolean => scope === "fn" || scope === "en";

interface Saved {
  readonly before: FolderBase;
  readonly receipts: readonly Applied[];
  readonly untouched: Untouched;
  /** styles.md asks for another look of a style, which the lines in it take. */
  readonly styled: boolean;
}

/**
 * Whether the save was asked for another set of sections or pages: a section's setup, or the break a section ends with,
 * with which its headers and footers go where no other section shows them.
 */
const sectionsAsked = (s: Saved): boolean =>
  s.receipts.some((r) => r.asked.some((a) => a.kind === "set_section")) ||
  blocksIn(s.before).some((part) => marksBy(part, [], () => part.flatMap((b) => (b.kind === "section_mark" ? [b.anchor] : []))).some((a) => !s.untouched.has(a)));
const marksBy = keptWith<readonly AnchorId[]>();

/** Whether a change of a block nobody touched follows from what the save was asked elsewhere. */
function follows(u: ChangedUnit, r: Applied, s: Saved, sections: boolean): boolean {
  // A decision takes both halves of a move, and a comment is on its own line under the block's.
  if (u.change === "comment" || r.asked.some((a) => a.kind === "review_revisions")) return true;
  // A field tied to the data of one that was filled (core/fields).
  if (r.notes.some((n) => n.note === "tied_followed" && n.anchors.includes(u.anchor))) return true;
  if (u.change === "text") return worded(u.before) === worded(u.after);
  if (u.change !== "format") return sections || isNotes(s.before.blocks.get(u.anchor)?.block.scope);
  return (
    s.styled ||
    sections ||
    s.before.captions?.includes(u.anchor) === true ||
    r.notes.some((n) => n.note === "languages_marked")
  );
}

/** The part of the file a story is, as a sentence names it. */
const partOf = (story: StoryScope): string =>
  story === "fn" ? "the footnotes" : story === "en" ? "the endnotes" : story === "body" ? "the body" : story.startsWith("hdr") ? "a page header" : "a page footer";

/** The refusal of a save that changed what no line asks for, by the first such place; none where there is none. */
export function unasked(s: Saved): FolderProblem[] {
  const sections = sectionsAsked(s);
  const { has, line } = s.untouched;
  const scopeOf = (a: AnchorId): StoryScope | undefined => s.before.blocks.get(a)?.block.scope;
  const units = s.receipts.flatMap((r) => r.changed.map((u) => ({ u, r })));
  const stray = units.find(({ u, r }) => has(u.anchor) && !follows(u, r, s, sections));
  if (stray !== undefined) {
    const at = line(stray.u.anchor);
    const part = partOf(scopeOf(stray.u.anchor) ?? "body");
    return [changedUnasked(at === undefined ? part : `${part} (${at.file} line ${at.line})`)];
  }
  // A story all of whose blocks nobody touched, changed though no unit names a block of it.
  const whole = (story: StoryScope): boolean => {
    const own = blocksIn(s.before).flatMap((part) => part.filter((b) => b.scope === story));
    return own.length > 0 && own.every((b) => has(b.anchor));
  };
  const named = new Set(units.map(({ u }) => scopeOf(u.anchor)));
  const decided = s.receipts.some((r) => r.asked.some((a) => a.kind === "review_revisions"));
  if (s.styled || sections || decided) return [];
  for (const r of s.receipts)
    for (const f of r.surfaces) {
      if (!("story" in f.surface) || (f.state === "proven_unchanged" && f.proof === "bytes_equal")) continue;
      if (named.has(f.surface.story) || !whole(f.surface.story)) continue;
      const { story } = f.surface;
      if (r.asked.some((a) => a.anchors.some((x) => scopeOf(x) === story))) continue;
      if (isNotes(story) && units.some(({ u }) => u.change === "inserted" || u.change === "deleted")) continue;
      return [changedUnasked(partOf(story))];
    }
  return [];
}

const changedUnasked = (part: string): FolderProblem =>
  problem(
    "core",
    null,
    `The save would have changed ${part} too, which no line asks for. Nothing was saved.`,
    { reason: { code: "core_fault", guard: "effect_mismatch", id: `unasked: ${part}` } },
  );
