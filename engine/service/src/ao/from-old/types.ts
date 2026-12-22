// What stands in an old file and in the one made from it, counted the same way in both, so that a loss on the way is
// named. Each form has a reader of its own here: LibreOffice makes the new file, and its word that it did is no count.

/** The places a document's words stand in: its text and text boxes, its headers and footers, its notes, its comments. */
export type Story = "text" | "headers" | "notes" | "comments";

/** What is counted by number in a document; an object is a file of another program in it, a chart or an equation too. */
export type DocThing = "tables" | "pictures" | "objects" | "footnotes" | "endnotes" | "comments";

/** A tracked change's side. */
export type Side = "inserted" | "deleted";

/** A document's words and things. */
export interface DocStands {
  readonly words: Readonly<Record<Story, readonly string[]>>;
  /** The words of tracked insertions and deletions, which stand in their story too; comments hold none. */
  readonly tracked: Readonly<Record<Side, Readonly<Record<"text" | "headers", readonly string[]>>>>;
  readonly things: Readonly<Record<DocThing, number>>;
  /** Pictures the file only links, which stand elsewhere, on a server or a disk. */
  readonly linked: number;
  readonly macros: boolean;
}

/** An old file's reading: what stands in it, that it needs a password, or that ao's reader of its form cannot read it. */
export type OldRead<T> =
  | { readonly kind: "read"; readonly stands: T }
  | { readonly kind: "locked" }
  | { readonly kind: "unread"; readonly why: string };
