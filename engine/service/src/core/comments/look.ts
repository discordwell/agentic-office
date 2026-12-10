// What a comment we write looks like in Word: its text in the document's "annotation text" paragraph style and its
// reference mark in its "annotation reference" character style, as Word writes a comment, each added as Word's
// built-in when the styles part lacks it; and its author's initials, which Word labels the comment with.
import type { OpenDocument } from "@agentic-office/contracts";
import { mainDocumentPart, relationshipsOf } from "../opc/index.ts";
import { builtinStyle, builtinXml } from "../styles/builtins.ts";
import type { Definition } from "../styles/define.ts";
import type { StyleSheet } from "../styles/index.ts";
import { related } from "../wml/index.ts";

/** The style ids a comment's paragraph and reference run take; null: the package has no styles part to name. */
export interface CommentLook {
  readonly text: string | null;
  readonly ref: string | null;
}

/** The id of the style of `type` named `name`, the document's own or the built-in to add; null with no styles part. */
function styleFor(
  sheet: StyleSheet,
  name: string,
  type: "paragraph" | "character",
  defs: Definition[],
): string | null {
  const own = [...sheet.byId.values()].find(
    (s) => s.type === type && s.name?.toLowerCase() === name,
  );
  if (own !== undefined) return own.id;
  const built = builtinStyle(sheet, name, type);
  if (built === null) return null;
  defs.push({ k: "style", id: built.id, xml: builtinXml(sheet, built) });
  return built.id;
}

/** The look of new comments in `doc`, and the style definitions it adds. */
export function commentLook(
  doc: OpenDocument,
  sheet: StyleSheet,
): { readonly look: CommentLook; readonly defs: readonly Definition[] } {
  if (related(relationshipsOf(doc, mainDocumentPart(doc)), "styles") === null)
    return { look: { text: null, ref: null }, defs: [] };
  const defs: Definition[] = [];
  const text = styleFor(sheet, "annotation text", "paragraph", defs);
  const ref = styleFor(sheet, "annotation reference", "character", defs);
  return { look: { text, ref }, defs };
}

export const personOf = (author: string): string => /\(([^()]+)\)\s*$/u.exec(author)?.[1] ?? author;

/**
 * The initials Word labels an author's comments with: each word's first letter, as "Mara Holtby" gives "DO". An agent's
 * author takes its person's initials.
 */
export function initialsOf(author: string): string {
  return personOf(author)
    .split(/\s+/u)
    .map((w) => /\p{L}/u.exec(w)?.[0] ?? "")
    .join("")
    .toUpperCase()
    .slice(0, 9);
}
