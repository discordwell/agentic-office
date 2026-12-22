// Footnotes put into a Word file as plain paragraphs, as large as its text, though the file has a style for them.
import { plainNotes, type Finding } from "@agentic-office/service/ao/check";
import { fresh, type WordLook } from "./parts.ts";

export const noteLookFindings = (at: WordLook): Finding[] =>
  fresh(at, (doc) =>
    plainNotes(doc).map(({ kind, size, would, style }) => ({
      key: `plain ${kind}s`,
      at: `the ${kind}s`,
      seen: `they stand as large as the text, in ${size} pt: their paragraphs have no style, and the file has one for them, "${style.name}", in ${would} pt`,
      fix: `Give each of their paragraphs that style (<w:pStyle w:val="${style.id}"/>)`,
      rank: 3,
    })),
  );
