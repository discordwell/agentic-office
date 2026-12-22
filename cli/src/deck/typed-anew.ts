// A slide's file typed anew: its head line with the slide's anchor, and under it lines as a new slide's, with none of
// the slide's own. It is the slide's still, so what a new slide's file leaves to the layout, its number, date and
// footer, stays though no line shows it, as for a file whose head line lost its anchor (heads.ts). Under another
// layout, a line that names a place both layouts have, `title: words`, whose own line is gone, is that place's own
// line, whose words the save changes as it gives the slide the layout. A line that names a form, or gives no words, is
// none: the new layout's place is empty for it once what stood there is deleted (placeholder-form.ts). Where no layout
// has the name on the head line, nothing says which places its lines mean: the slide stays as it is until one does.
import { allPieces, parseSlide, type PieceNode, type SlideDoc } from "@agentic-office/service/ao/deck";
import type { Noted } from "./change.ts";
import { isFoot } from "./comes.ts";
import { knownOf, type DeckBase, type SlideBase } from "./folder.ts";
import { comesMissing, withLines } from "./heads.ts";
import { nameOf } from "./kinds.ts";
import { noLayout } from "./layout-name.ts";
import { formLine } from "./placeholder-form.ts";
import { ownFiles } from "./repeats.ts";

const hasWords = (p: PieceNode): boolean => (p.text ?? "") !== "" || p.paras.some((x) => x.text !== "");
/** A line that names a place of a layout, with no anchor. */
const isNewPlace = (p: PieceNode): boolean => p.anchor === null && p.kind === "placeholder" && !isFoot(p);

/** Whether a file holds new lines and none of the slide's own but its number's, date's and footer's. */
function isAnew(doc: SlideDoc, was: SlideDoc): boolean {
  const own = new Set(was.pieces.filter((p) => !isFoot(p)).flatMap((p) => allPieces([p]).flatMap((x) => [x.anchor, ...x.paras.map((y) => y.anchor)])));
  const now = doc.pieces.filter((p) => !isFoot(p));
  return now.length > 0 && allPieces(now).every((p) => (p.anchor === null || !own.has(p.anchor)) && p.paras.every((x) => x.anchor === null || !own.has(x.anchor)));
}

interface Anew {
  readonly files: ReadonlyMap<string, string>;
  readonly noted: readonly Noted[];
  /** Why a file is refused whole, by the file. */
  readonly refused: ReadonlyMap<string, string>;
}

const slideOf = (base: DeckBase, doc: SlideDoc): SlideBase | undefined => base.slides.find((s) => s.anchor === doc.head?.anchor);

/** The agent's files with the number, date and footer lines of each slide typed anew, and those refused for their layout. */
export function typedAnew(base: DeckBase, files: ReadonlyMap<string, string>, refused: ReadonlyMap<string, string>): Anew {
  const [out, why] = [new Map(files), new Map(refused)];
  const noted: Noted[] = [];
  for (const [file, doc] of ownFiles(base, files, new Set(refused.keys()))) {
    const s = slideOf(base, doc);
    const layout = doc.head?.layout ?? null;
    if (s === undefined) continue;
    if (layout !== null && layout !== s.layout && base.layouts[layout] === undefined && doc.pieces.some(isNewPlace)) {
      why.set(file, `${noLayout(base.layouts, layout)}. Nothing of this file is written until its first line names one of them, as its lines name the places of that layout`);
      continue;
    }
    const was = parseSlide(base.files[s.file] ?? "", knownOf(base), base.layouts);
    const kept = isAnew(doc, was) ? comesMissing(doc, was, base, s) : { names: [], lines: [] };
    if (kept.lines.length === 0) continue;
    out.set(file, withLines(files.get(file) ?? "", kept.lines));
    noted.push({ at: { file, line: null }, note: `typed anew with no line of its ${kept.names.join(" and ")}, which the slide keeps; a save takes it off once its line alone is deleted` });
  }
  return { files: out, noted, refused: why };
}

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
