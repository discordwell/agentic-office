// A list level's own typeface and size, taken off where they only copied those of the paragraphs it numbers
// (ops/style-copies.ts): its numbers are then drawn as their paragraphs' marks are, and so in their style's new look.
import { nextRunProps, type RunFormat } from "../revisions/write/format.ts";
import { wAt } from "../revisions/write/xml.ts";
import { child, type Named } from "../wml/names.ts";
import { elementRange, type XmlSplice } from "../xml/index.ts";

export interface LevelFollows {
  readonly k: "level_follows";
  /** Its w:lvl in the numbering part. */
  readonly level: number;
  readonly format: RunFormat;
}

/** The splices that take what follows off each level's w:rPr. */
export const followSplices = (n: Named, levels: readonly LevelFollows[]): XmlSplice[] =>
  levels.flatMap(({ level, format }) => {
    const rPr = child(n, level, "w:rPr");
    if (rPr < 0) return [];
    const w = wAt(n.t, level);
    const left = nextRunProps(n, level, format, "");
    return [{ ...elementRange(n.t, rPr), text: left === "" ? "" : `<${w.el("rPr")}>${left}</${w.el("rPr")}>` }];
  });
