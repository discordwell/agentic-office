// A file as it is now against the file as it was, whoever changed it: what a person would mind.
export { errorTexts, type ErrorText } from "./error-texts.ts";
export { bookAlone, bookChange, bookWorked, type BookChange } from "./book.ts";
export { repairedIn } from "./book-repaired.ts";
export type { BookRead } from "./book-things.ts";
export { newErrors } from "./book-values.ts";
export { deckAlone, deckChange } from "./deck.ts";
export { bodyWords, slideName, slidesNow, type DeckRead } from "./deck-things.ts";
export { pdfAlone, pdfChange, pdfRead } from "./pdf.ts";
export type { PdfRead } from "./pdf-things.ts";
export { wordAlone, wordChange, wordUntrue } from "./word.ts";
export { headingText, pagedContents, type PagedContents, type PagedEntry } from "./word-contents.ts";
export { untrueFindings, cut, type Finding } from "./things.ts";
export { unseenWords, type Unseen } from "./word-unseen.ts";
export { answersIn, type Answer } from "./word-answers.ts";
export { twiceMarked, type TwiceMarked } from "./word-marks.ts";
export { tableNames } from "./word-tokens.ts";
export { countedOn, type Counting } from "./word-counting.ts";
export { plainContents } from "./word-plain-contents.ts";
