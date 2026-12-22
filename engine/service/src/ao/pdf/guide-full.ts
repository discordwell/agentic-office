// The full form's example and checks for a PDF: a field of its form filled and a box ticked, where it has them, and a
// note on words of a page, or on the first page where none has words to name.
import type { PdfProjection } from "@agentic-office/contracts";
import { NEW_WORDS, type GuideFull, type Shown } from "@agentic-office/contracts/folder";
import { fieldsFile, lineOf, type FieldEntry } from "./fields.ts";

/** An entry a save writes, with no fact on its line that limits what it takes. */
const plain = (e: FieldEntry): boolean => e.why === null && !/\[/u.test(e.prefix);

function filled(x: PdfProjection): Shown[] {
  const { entries } = fieldsFile(x.facts.doc, x);
  const text = entries.find((e) => plain(e) && e.kind === "text" && e.value === "");
  const box = entries.find((e) => plain(e) && e.kind === "box" && e.value === "unchecked");
  return [
    ...(text === undefined
      ? []
      : [
          { says: "fields.md has this empty field", lines: [lineOf(text)] },
          {
            says: "It filled, all before its value kept",
            lines: [lineOf({ ...text, value: NEW_WORDS })],
          },
        ]),
    ...(box === undefined
      ? []
      : [{ says: "A box of fields.md ticked", lines: [lineOf({ ...box, value: "checked" })] }]),
  ];
}

/** Three words that start a paragraph of a page and stand once on it. */
function wordsOn(x: PdfProjection): { readonly page: number; readonly words: string } | null {
  for (const pg of x.pages) {
    const all = pg.blocks.map((b) => b.text).join("\n");
    for (const b of pg.blocks) {
      const words = /^\p{L}+ \p{L}+ \p{L}+(?= )/u.exec(b.text)?.[0];
      if (words !== undefined && all.split(words).length === 2) return { page: pg.page, words };
    }
  }
  return null;
}

function noted(x: PdfProjection): Shown[] {
  const on = wordsOn(x);
  if (on === null)
    return [
      {
        says: "A note at the top of page 1, put in at the end of notes.md",
        lines: [`on page 1: ${NEW_WORDS}`],
      },
    ];
  return [
    {
      says: `A note on words of page ${on.page}, put in at the end of notes.md`,
      lines: [`on page ${on.page} "${on.words}": ${NEW_WORDS}`],
    },
  ];
}

export function pdfFull(x: PdfProjection): GuideFull {
  return {
    example: [...filled(x), ...noted(x)],
    read: "read each page's text in pages/, and fields.md and notes.md, before you change any line.",
    edit: "change the lines the request asks for, put new ones in where they go, and leave every other line as it is.",
    look: "open each page's picture the save names.",
    answer: [],
    page: "page",
    check: [
      "Each value stands in its own box or line, whole, over no printed words.",
      "Each note is on the words or the figure it is about.",
      "The pages are in the order the request asks for, none missing, none turned the wrong way.",
    ],
  };
}
