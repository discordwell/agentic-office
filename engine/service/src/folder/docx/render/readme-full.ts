// The full form's example and checks for a Word file: a paragraph of the body changed in the commonest ways, or, where
// the body has none of plain words, the lines of a new part.
import {
  firstBold,
  NEW_WORDS,
  wordsChanged,
  type GuideFull,
  type Shown,
} from "@agentic-office/contracts/folder";
import type { DocOp } from "@agentic-office/types";
import type { Unit } from "./body.ts";
import type { BodyFile } from "./split.ts";

/** A paragraph's line of plain words: no look, mark, sign or number of its own. */
const PLAIN = /^(\{[0-9a-z]{6}\}) (\p{L}+,? [\p{L}\p{N} ⍽,.;:'’"“”()%&/–—-]*)$/u;
/** Enough words to change two in their middle, and few enough characters to show the line three times. */
const [WORDS, CHARS] = [6, 140];

interface Found {
  readonly path: string;
  readonly line: number;
  readonly anchor: string;
  readonly words: string;
}

/** A text box a paragraph holds has the line after the paragraph's words: no line goes in between. */
const boxed = (next: Unit | undefined): boolean => next?.lines[0]?.includes("⟦text box") === true;

function plainLine(body: readonly BodyFile[]): Found | null {
  for (const f of body) {
    let line = 1;
    for (const [k, u] of f.units.entries()) {
      const [, anchor, words] = (u.lines.length === 1 ? PLAIN.exec(u.lines[0] ?? "") : null) ?? [];
      const fits = words !== undefined && words.length <= CHARS && words.split(" ").length >= WORDS;
      if (anchor !== undefined && fits && !boxed(f.units[k + 1]))
        return { path: f.path, line, anchor, words };
      line += u.lines.length;
    }
  }
  return null;
}

const changed = (f: Found): Shown[] => [
  { says: `${f.path} line ${f.line} reads`, lines: [`${f.anchor} ${f.words}`] },
  { says: "Its words changed, the {anchor} kept", lines: [`${f.anchor} ${wordsChanged(f.words)}`] },
  {
    says: "A paragraph put in on the line after it, with no anchor",
    lines: [`${NEW_WORDS} for a paragraph of its own.`],
  },
  {
    says: "A look set, the paragraph centered and its first words bold",
    lines: [`${f.anchor} [centered] ${firstBold(f.words)}`],
  },
];

const newPart = (path: string): Shown => ({
  says: `New lines, put in ${path} above its ⟦end of the document⟧ line`,
  lines: [
    `# ${NEW_WORDS} for a heading`,
    `${NEW_WORDS} for a paragraph.`,
    `- ${NEW_WORDS} for a list item`,
    "| Item | Amount |",
    `| ${NEW_WORDS} | 12 |`,
  ],
});

/** The ops the example's lines take; a file that lacks one, such as a protected form, is shown no example. */
const NEEDS: readonly DocOp["op"][] = ["replace_text", "insert_blocks", "set_paragraph"];

export function docxFull(
  body: readonly BodyFile[],
  expressible: ReadonlySet<DocOp["op"]>,
): GuideFull {
  const found = plainLine(body);
  const last = body.at(-1);
  const example =
    last === undefined || !NEEDS.every((op) => expressible.has(op))
      ? []
      : found === null
        ? [newPart(last.path)]
        : changed(found);
  return {
    example,
    read: "read the body's lines to the last one before you change any.",
    edit: "change the lines the request asks for, put new ones in where they go, and leave every other line as it is.",
    look: '`ao look "<file>"`. Open each page\'s picture it names.',
    answer: [],
    page: "page",
    check: [
      "No words cut off, over other words or past the page's edge.",
      "No heading alone at a page's foot, no last page of a line or two.",
      "Each new line, row or table looks like its neighbours.",
    ],
  };
}
