// Footnotes put into a Word file as plain paragraphs, as large as its text, though the file has a style for them; and the
// marks of notes that print as plain figures, or as one number where two of them stand side by side.
import { cut, flatMarks, metMarks, plainNotes, type Finding } from "@agentic-office/service/ao/check";
import { fresh, type WordLook } from "./parts.ts";

const plain = (at: WordLook): Finding[] =>
  fresh(at, (doc) =>
    plainNotes(doc).map(({ kind, size, would, style }) => ({
      key: `plain ${kind}s`,
      at: `the ${kind}s`,
      seen: `they stand as large as the text, in ${size} pt: their paragraphs have no style, and the file has one for them, "${style.name}", in ${would} pt`,
      fix: `Give each of their paragraphs that style (<w:pStyle w:val="${style.id}"/>)`,
      rank: 3,
    })),
  );

const flat = (at: WordLook): Finding[] =>
  fresh(at, (doc) =>
    flatMarks(doc).map(({ kind, style, inNotes, beside }) => ({
      key: `flat ${kind} marks ${inNotes ? "there" : "here"}`,
      at: inNotes ? `the ${kind}s` : `the text's ${kind} marks`,
      seen: `the ${inNotes ? "number before each" : "marks"} ${inNotes ? "prints" : "print"} as a plain figure ${inNotes ? "against its words" : "among the words"}, "${cut(beside)}": the style "${style}" is not in the file`,
      fix: `Raise ${inNotes ? "it" : "them"} (<w:vertAlign w:val="superscript"/> in the w:rPr of each w:${kind}${inNotes ? "Ref" : "Reference"}'s run), or bring that style over too`,
      rank: 2,
    })),
  );

const met = (at: WordLook): Finding[] =>
  fresh(at, (doc) =>
    metMarks(doc).map((words) => ({
      key: `met marks ${words}`,
      at: `the paragraph "${cut(words)}"`,
      seen: "the marks of two notes stand side by side in it, which reads as one number, 1 and 2 as 12",
      fix: "Put each mark behind the words its note is about, or a raised comma between them",
      rank: 3,
    })),
  );

export const noteLookFindings = (at: WordLook): Finding[] => [...plain(at), ...flat(at), ...met(at)];
