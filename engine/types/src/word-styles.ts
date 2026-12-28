// The operation that gives a Word document a style of its own.

/**
 * Defines the paragraph style `name`, based on the style `like`, by id or name, and followed by what follows that one: it
 * looks as that does until set_paragraph gives it a look (SetParagraph.ofStyle). Not a revision, as Word tracks none.
 */
export interface MakeStyle {
  readonly op: "make_style";
  readonly name: string;
  readonly like: string;
}
