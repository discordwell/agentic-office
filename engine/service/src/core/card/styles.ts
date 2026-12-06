// The paragraph styles whose look a turn changed: a style's spacing or face changes no block's text, so the card names
// the style and what it has now, which every paragraph of it takes.
import type { ChangeCard, DocState } from "@agentic-office/contracts";
import {
  effectiveProps,
  paragraphStyleName,
  styleParaProps,
  type StyleSheet,
} from "../styles/index.ts";
import { readDocument } from "../wml/index.ts";

const ALIGNED: Readonly<Record<string, string>> = {
  center: "centered",
  right: "right-aligned",
  end: "right-aligned",
  both: "justified",
};
const pt = (twips: number | undefined): number => Math.round((twips ?? 0) / 2) / 10;

/** A style's look as words, one per property, in a fixed order: "Calibri", "11 pt", "8 pt after", "line 1.15". */
function lookOf(sheet: StyleSheet, id: string): readonly string[] {
  const run = effectiveProps(sheet, id, null, {});
  const p = styleParaProps(sheet, id);
  const line =
    (p.lineRule ?? "auto") === "auto"
      ? `line ${Math.round(((p.line ?? 240) / 240) * 100) / 100}`
      : `line ${p.lineRule === "exact" ? "exactly" : "at least"} ${pt(p.line)} pt`;
  return [
    run.font ?? "",
    run.sz === undefined ? "" : `${Number(run.sz) / 2} pt`,
    `${pt(p.before)} pt before`,
    `${pt(p.after)} pt after`,
    line,
    p.keepNext === true ? "kept with next" : "not kept with next",
    ALIGNED[p.align ?? ""] ?? "left-aligned",
  ];
}

export function stylesChanged(base: DocState, draft: DocState): NonNullable<ChangeCard["styles"]> {
  const was = readDocument(base.doc).sheet;
  const now = readDocument(draft.doc).sheet;
  return [...now.byId].flatMap(([id, def]) => {
    if (def.type !== "paragraph" || !was.byId.has(id)) return [];
    const before = lookOf(was, id);
    const words = lookOf(now, id).filter((w, k) => w !== before[k] && w !== "");
    return words.length === 0 ? [] : [{ style: paragraphStyleName(now, id), now: words }];
  });
}
