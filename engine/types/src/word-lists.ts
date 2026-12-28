// The blocks a Word document makes from itself: a list of its headings or captions, and a caption with its number.

/**
 * A new list of contents (NewBlock.contents): the body's headings of level 1 to `levels`, or its captions of the series
 * `captions`, by its SEQ fields' name or the word before their numbers. The block's `text`, with its `marks`, is a line
 * over it.
 */
export type NewContents = { readonly levels: number } | { readonly captions: string };

/** A new caption (NewBlock.caption), the block's `text` its words after the label and the number. */
export interface NewCaption {
  /** Left out: that of the document's captions of such things, else "Table" beside a table and "Figure" elsewhere. */
  readonly label?: string;
}
