// The mark of a page's end in a Word file's body, " ⟨page 2 ends here⟩" at the end of the line it falls on: a fact ao
// writes and no part of the line, so whoever reads the body as the document reads it without. The document's own words
// of that form are written with a backslash, "\⟨page 2 ends here⟩".
const MARK = / ?(?<!\\)⟨page \d+ ends[^⟩\n]*⟩/gu;

export const unmarked = (text: string): string => text.replace(MARK, "");
