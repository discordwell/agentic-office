// Words with their anchors put under the `notes` line of a slide that has no notes yet: cut from the slide's own text,
// or from another slide's file or notes. A slide with no notes has no page for them that takes a moved paragraph, so the
// words are read as the notes' first lines, typed there, and the paragraph they came from goes from its place.
import { parseSlide } from "@agentic-office/service/ao/deck";
import { knownOf, type DeckBase } from "./folder.ts";
import { ownFiles } from "./repeats.ts";

/** The agent's files with no anchor on a line of the first notes of a slide. */
export function firstNotes(base: DeckBase, files: ReadonlyMap<string, string>, refused: ReadonlySet<string>): ReadonlyMap<string, string> {
  const out = new Map(files);
  const known = knownOf(base);
  for (const [file, now] of ownFiles(base, files, refused)) {
    const put = new Set((now.notes?.paras ?? []).flatMap((x) => (x.anchor === null ? [] : [x.line])));
    const was = base.slides.find((s) => s.anchor === now.head?.anchor);
    if (put.size === 0 || was === undefined) continue;
    const had = parseSlide(base.files[was.file] ?? "", known, base.layouts).notes?.paras ?? [];
    if (had.length > 0) continue;
    const lines = (files.get(file) ?? "").split("\n");
    out.set(file, lines.map((l, i) => (put.has(i + 1) ? l.replace(/\{\w{6}\} ?/u, "") : l)).join("\n"));
  }
  return out;
}
