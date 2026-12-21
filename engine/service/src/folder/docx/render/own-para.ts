// A paragraph's own look in the folder's words: its indent and tab stops, and with its style's look, a body line's own
// spacing, alignment, border and fill (look-words.ts), which a line's or a cell's [ ] shows.
import type { AnchorId, TabStop } from "@agentic-office/types";
import { paraLookWords } from "@agentic-office/contracts/marks";
import { attr, child, children, type Named, type WPara } from "../../../core/index.ts";
import { cellSpaceWords, ownAlignWord, ownLookWords, type SharedSpace } from "./look-words.ts";
import type { StyleLook } from "./style-look.ts";

const pt = (twips: number | undefined): number | undefined =>
  twips === undefined ? undefined : twips / 20;

/** An indent in twips as look words: indent 35.45 pt · hanging 35.45 pt. */
export const indentWords = (twips: { readonly left?: number; readonly first?: number } | null): string[] =>
  paraLookWords(
    twips === null ? null : { left: pt(twips.left) ?? 0, first: pt(twips.first) ?? 0 },
    [],
  );

/** A paragraph's own indent and tab stops as look words; none for a list item, whose list sets its indent. */
function ownParaWords(n: Named, para: WPara): string[] {
  if (para.numPr !== null) return [];
  const own = para.para;
  const tabs = child(n, child(n, para.at, "w:pPr"), "w:tabs");
  const stops = (tabs < 0 ? [] : children(n, tabs)).flatMap((t) => {
    const val = attr(n, t, "w", "val");
    const leader = attr(n, t, "w", "leader");
    if (val === "clear" || n.name[t] !== "w:tab") return [];
    const align = ["center", "right", "decimal", "bar"].find(
      (a) => a === val || (a === "right" && val === "end"),
    );
    const lead = ["dot", "hyphen", "underscore", "heavy", "middleDot"].find((l) => l === leader);
    return [
      {
        pos: Number(attr(n, t, "w", "pos") ?? 0) / 20,
        ...(align === undefined ? {} : { align: align as NonNullable<TabStop["align"]> }),
        ...(lead === undefined ? {} : { leader: lead as NonNullable<TabStop["leader"]> }),
      },
    ];
  });
  const indent = Object.fromEntries(
    (["left", "right", "first"] as const).flatMap((k) => {
      const v = pt(own[k]);
      return v === undefined ? [] : [[k, v]];
    }),
  );
  return paraLookWords(indent, stops);
}

/** A cell paragraph's style's look, of which its [ ] shows its own where it differs, and its table's shared space. */
export interface CellStyle {
  readonly cell: StyleLook;
  readonly shared: SharedSpace | undefined;
}

/**
 * A text block's own indent and tab words into `into`, where faces show; with its style's look, a body line's
 * own spacing, alignment, border and fill words too, and a cell paragraph's own space and alignment where its style
 * gives another, those of them a cell's [ ] takes (parse/line.ts).
 */
export function ownLooksInto(
  into: Map<AnchorId, readonly string[]>,
  anchor: AnchorId,
  named: Named | undefined,
  para: WPara,
  style: StyleLook | CellStyle,
): void {
  const own: (string | null)[] =
    "cell" in style
      ? [
          ...cellSpaceWords(para.para, style.cell, style.shared),
          ownAlignWord(para.para, style.cell.align),
        ]
      : ownLookWords(para.para, style);
  const words = [
    ...(named === undefined ? [] : ownParaWords(named, para)),
    ...own.filter((w): w is string => w !== null),
  ];
  if (words.length > 0) into.set(anchor, words);
}
