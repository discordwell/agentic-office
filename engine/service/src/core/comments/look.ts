// What a comment we write looks like in Word: its text in the document's "annotation text" paragraph style and its
// reference mark in its "annotation reference" character style, as Word writes a comment, each added as Word's
// built-in when the styles part lacks it; and its author's initials, which Word labels the comment with.
import type { OpenDocument } from "@agentic-office/contracts";
import type { ToolActor } from "@agentic-office/types";
import { mainDocumentPart, partXml, relationshipsOf } from "../opc/index.ts";
import { builtinStyle, builtinXml } from "../styles/builtins.ts";
import type { Definition } from "../styles/define.ts";
import type { StyleSheet } from "../styles/index.ts";
import { related } from "../wml/index.ts";

/** The style ids a comment's paragraph and reference run take; null: the package has no styles part to name. */
export interface CommentLook {
  readonly text: string | null;
  readonly ref: string | null;
}

/**
 * The id of the style of `type` named `name`, the document's own or the built-in to add; null with no styles part.
 * `written`: the comments the file has. Where they name the built-in's id and the file defines no such style, as
 * python-docx writes them, a new comment names it too: a definition would give theirs another look.
 */
function styleFor(
  sheet: StyleSheet,
  name: string,
  type: "paragraph" | "character",
  defs: Definition[],
  written: string,
): string | null {
  const own = [...sheet.byId.values()].find(
    (s) => s.type === type && s.name?.toLowerCase() === name,
  );
  if (own !== undefined) return own.id;
  const built = builtinStyle(sheet, name, type);
  if (built === null) return null;
  if (written.includes(`"${built.id}"`)) return built.id;
  defs.push({ k: "style", id: built.id, xml: builtinXml(sheet, built) });
  return built.id;
}

/** The look of new comments in `doc`, and the style definitions it adds. */
export function commentLook(
  doc: OpenDocument,
  sheet: StyleSheet,
): { readonly look: CommentLook; readonly defs: readonly Definition[] } {
  const parts = relationshipsOf(doc, mainDocumentPart(doc));
  if (related(parts, "styles") === null) return { look: { text: null, ref: null }, defs: [] };
  const comments = partXml(doc, related(parts, "comments") ?? "");
  const written = comments?.ok === true ? comments.xml.text : "";
  const defs: Definition[] = [];
  const text = styleFor(sheet, "annotation text", "paragraph", defs, written);
  const ref = styleFor(sheet, "annotation reference", "character", defs, written);
  return { look: { text, ref }, defs };
}

type Signer = Pick<ToolActor, "kind" | "author">;

/**
 * The name an actor signs a note with: a person's own as it is given, brackets and all; an agent's, given as
 * "label (person)" by a host that names whom it acts for, the person's.
 */
export const signerOf = (actor: Signer): string =>
  actor.kind === "person"
    ? actor.author
    : (/\(([^()]+)\)\s*$/u.exec(actor.author)?.[1] ?? actor.author);

/**
 * The initials Word labels an actor's comments with: each word's first letter, as "Mara Holtby" gives "MH", from the
 * words before the first bracket where there are any.
 */
export function initialsOf(actor: Signer): string {
  const name = signerOf(actor);
  const bare = name.split("(")[0] ?? "";
  return (/\p{L}/u.test(bare) ? bare : name)
    .split(/\s+/u)
    .map((w) => /\p{L}/u.exec(w)?.[0] ?? "")
    .join("")
    .toUpperCase()
    .slice(0, 9);
}
