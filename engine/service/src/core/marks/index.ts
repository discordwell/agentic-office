// What the line's marks need from the document: whether a view shows them at all (DocArmSwitches.lineMarks), and
// the marks a paragraph's style gives its runs, which a line leaves unprinted where every word carries them. The
// folder reads the same marks for what it leaves unprinted.
import type { Mark, ViewContext } from "@agentic-office/contracts";
import { keptWith } from "../kept.ts";
import { effectiveProps, marksOf, type StyleSheet } from "../styles/index.ts";
import type { WPara } from "../wml/index.ts";

export function showsMarks(view: Pick<ViewContext, "policy" | "file">): boolean {
  return view.policy.docArm(view.file).lineMarks;
}

const marksBy = keptWith<readonly Mark[]>();

/** A paragraph's style's own marks: a run of it with no direct formatting shows these. */
export function styleMarksOf(sheet: StyleSheet, para: WPara | null): readonly Mark[] {
  const id = para?.styleId ?? sheet.defaultParagraph;
  const props = effectiveProps(sheet, id, null, {});
  return marksBy(props, [], () => marksOf(props));
}
