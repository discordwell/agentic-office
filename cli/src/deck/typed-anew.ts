// A slide's file typed anew under another layout: its head line with the slide's anchor, and under it lines as a new
// slide's, with none of the slide's own. A line that names a place both layouts have, `title: words`, whose own line is
// gone, is that place's own line, whose words the save changes as it gives the slide the layout. A line that names a
// form, or gives no words, is none: the new layout's place is empty for it once what stood there is deleted
// (placeholder-form.ts).
import { parseSlide, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import { isFoot } from "./comes.ts";
import { knownOf, type DeckBase, type SlideBase } from "./folder.ts";
import { nameOf } from "./kinds.ts";
import { formLine } from "./placeholder-form.ts";
import { ownFiles } from "./repeats.ts";

const hasWords = (p: PieceNode): boolean => (p.text ?? "") !== "" || p.paras.some((x) => x.text !== "");
/** A line that names a place of a layout, with no anchor. */
const isNewPlace = (p: PieceNode): boolean => p.anchor === null && p.kind === "placeholder" && !isFoot(p);

const slideOf = (base: DeckBase, doc: SlideDoc): SlideBase | undefined => base.slides.find((s) => s.anchor === doc.head?.anchor);

/** The agent's files with each line of a place that a slide's new layout has too under that place's anchor. */
export function placesKept(base: DeckBase, files: ReadonlyMap<string, string>, refused: ReadonlySet<string>): ReadonlyMap<string, string> {
  const out = new Map(files);
  const held = [...files.values()].join("\n");
  for (const [file, doc] of ownFiles(base, files, refused)) {
    const s = slideOf(base, doc);
    const to = doc.head?.layout ?? null;
    if (s === undefined || to === null || to === s.layout) continue;
    const was = parseSlide(base.files[s.file] ?? "", knownOf(base), base.layouts);
    const gone = was.pieces.filter((p) => p.anchor !== null && !held.includes(`{${p.anchor}}`) && p.rows.length === 0 && p.chart === null);
    const lines = (files.get(file) ?? "").split("\n");
    for (const p of doc.pieces.filter((x) => isNewPlace(x) && (base.layouts[to] ?? []).includes(nameOf(x)))) {
      const at = gone.findIndex((x) => nameOf(x) === nameOf(p));
      if (at < 0 || formLine(p) !== null || !hasWords(p)) continue;
      const [own] = gone.splice(at, 1);
      // A line whose words stand on those under it has no `: ` of its own, as the folder shows it.
      const line = lines[p.line - 1] ?? "";
      lines[p.line - 1] = `{${own?.anchor ?? ""}} ${(p.text ?? "") === "" ? line.replace(/:\s*$/u, "") : line}`;
    }
    out.set(file, lines.join("\n"));
  }
  return out;
}
