// A paragraph as the folder shows its looks: its words with their own faces, its style's face and its mark's.
import type { InlineToken, ProjectedBlock, RunLook } from "@agentic-office/contracts";
import type { Script } from "@agentic-office/contracts/marks";
import {
  effectiveProps,
  numberDrawn,
  present,
  statesLook,
  type WDoc,
  type WPara,
} from "../../../core/index.ts";
import { markLook } from "../../../core/projection/looks.ts";
import type { MarkFace } from "./faces.ts";
import { styleFace } from "./style-look.ts";

/**
 * A text block's words with their own faces, its style's face, and its paragraph mark's own face, which words typed
 * into it take, when the read matches the block. `theirs`: another author's change of the mark's face is pending;
 * `scripts`: those the document's words are written in.
 */
export function faced(
  b: ProjectedBlock,
  para: WPara,
  wdoc: WDoc,
  theirs: boolean,
  scripts: readonly Script[],
): { readonly inline: readonly InlineToken[]; readonly style: RunLook; readonly mark: MarkFace } | null {
  if (!("text" in b)) return null;
  const pStyle = para.styleId ?? wdoc.sheet.defaultParagraph;
  const read = present(para.pieces, wdoc, { sheet: wdoc.sheet, pStyle });
  const styled = effectiveProps(wdoc.sheet, pStyle, null, {});
  const own = para.markProps;
  const mark = {
    look: markLook(own, effectiveProps(wdoc.sheet, pStyle, null, own), styled, scripts),
    states: !theirs && statesLook(own),
    number: numberDrawn(wdoc, para, pStyle),
  };
  return read.text === b.text
    ? { inline: read.inline, style: styleFace(wdoc.sheet, pStyle, scripts), mark }
    : null;
}
