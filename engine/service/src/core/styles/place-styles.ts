// Word's styles for lines that belong to one place of a document: its name, its contents list and other lists of
// places, its headers and footers, its notes, its captions. Such a line is never the document's text, however many of
// them it has, so no line written in the text means one or looks like one unless it says so.

/** A document's name and the line under it. */
const NAMES: ReadonlySet<string> = new Set(["title", "subtitle"]);
const PLACES: ReadonlySet<string> = new Set([
  "toc heading",
  "toa heading",
  "table of authorities",
  "table of figures",
  "index heading",
  "header",
  "footer",
  "footnote text",
  "endnote text",
  "caption",
]);

/** Whether a paragraph style, by its name, is one of Word's for a line of a contents list or an index. */
export const isContentsStyle = (name: string): boolean => /^(?:toc|index) [1-9]$/iu.test(name);

/** Whether a paragraph style, by its name, is Word's for a document's name or the line under it. */
export const isNameStyle = (name: string): boolean => NAMES.has(name.toLowerCase());

/** Whether a paragraph style, by its name, is one of Word's for lines that belong to one place of a document. */
export const isPlaceStyle = (name: string): boolean =>
  isNameStyle(name) || PLACES.has(name.toLowerCase()) || isContentsStyle(name);
