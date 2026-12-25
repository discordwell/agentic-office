// A section that is set to landscape while its page is as high as an upright one: Word lays a page out by its width and
// its height, and python-docx's `orientation` changes neither.
import type { OpenDocument } from "@agentic-office/contracts";
import { attr, child, sectionProps, setupOf } from "../../core/index.ts";
import { listed, type Finding } from "./things.ts";
import { wordRead } from "./word-read.ts";

/** In twips. */
const INCH = 1440;
const inches = (twips: number): string => `${Number((twips / INCH).toFixed(1))} in`;

/** One line for all sections of the text that are so. */
export function halfTurned(doc: OpenDocument): Finding[] {
  const n = wordRead(doc).view.wdoc.stories.find((s) => s.scope === "body")?.named;
  if (n === undefined) return [];
  const all = sectionProps(n).map((at, i) => {
    const size = child(n, at, "w:pgSz");
    return { ...setupOf(n, at), place: String(i + 1), isWide: size >= 0 && attr(n, size, "w", "orient") === "landscape" };
  });
  const off = all.filter((s) => s.isWide && s.width < s.height);
  const [first] = off;
  if (first === undefined) return [];
  return [
    {
      key: "landscape page upright",
      at: all.length === 1 ? "the pages" : `the pages of section${off.length === 1 ? "" : "s"} ${listed(off.map((s) => s.place))}`,
      seen: `they are set to landscape, but are ${inches(first.width)} wide and ${inches(first.height)} high, so they stand upright`,
      fix: "Swap the two (python-docx: section.page_width, section.page_height = section.page_height, section.page_width)",
      rank: 1,
    },
  ];
}
