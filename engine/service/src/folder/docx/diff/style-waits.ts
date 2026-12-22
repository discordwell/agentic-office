// A styles.md line typed for a style no line has: how it reads against the style's own look, which the folder does not
// show, and what a save says of it: Header's look, which the file's header in another style does not show, or a name no
// style has.
import type { FolderBase, FolderNote, LineAt } from "@agentic-office/contracts/folder";
import type { Row } from "./styles.ts";

/**
 * The line `typed` for a style whose look no line showed, `unseen` the row that look would have: a word the line leaves
 * out was never seen there, so it stays as the style has it and is no word taken off.
 */
export const overUnseen = (unseen: Row, typed: Row): Row => ({
  ...typed,
  spacing: { ...unseen.spacing, ...typed.said },
  face: typed.face ?? (Object.keys(typed.fonts).length > 0 ? null : unseen.face),
  ink: typed.ink ?? unseen.ink,
  langs: typed.langs.length > 0 ? typed.langs : unseen.langs,
  rest: typed.rest === "" ? unseen.rest : typed.rest,
});

/** The note of a look written for a header's or footer's own style, which no line has, where the file's has another. */
export function otherMargin(base: FolderBase, style: string, at: LineAt): FolderNote[] {
  const which = (["header", "footer"] as const).find((w) => w === style.toLowerCase());
  const scope = which === "header" ? "hdr" : "ftr";
  const other = [...base.blocks.values()].some(({ block }) => block.scope.startsWith(scope));
  return which !== undefined && other ? [{ note: "margin_style", at, which }] : [];
}

/** Why a line for a style neither the file nor Word has is not written. */
export const noSuchStyle = (style: string): string =>
  `The document has no paragraph style ${style}, and a save makes no style of a new name: write the look on the line of a style the document has, and put that style in the [ ] of the lines that take it.`;

/** Why a style's line is not written in a save that leaves the body no paragraph. */
export const NO_PARAGRAPH =
  "This save leaves the document no paragraph to change a style through: the next save writes this line.";
