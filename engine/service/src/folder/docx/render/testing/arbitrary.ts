// Blocks of text heavy in the folder's markup characters, with marks, links and atoms, for the escapes and pure
// checks. Each piece is one a reader could meet in a document: an asterisk in a formula, brackets around a
// placeholder, a pipe in a code, the signs ⟦ ⟨ ⍽ ⇥ ↵ typed as text.
import type { InlineToken, Mark, TextBlock } from "@agentic-office/contracts";
import * as fc from "fast-check";
import { NBSP } from "@agentic-office/contracts/marks";
import { textBlock } from "./index.ts";

const PIECES = [
  "a",
  "b",
  "fee",
  " ",
  "  ",
  "*",
  "**",
  "***",
  "~",
  "~~",
  "\\",
  "\\*",
  "[",
  "]",
  "(",
  ")",
  "[^1]",
  "[x](y)",
  "<u>",
  "</u>",
  "<sup>",
  "<",
  "⟦",
  "⟧",
  "⟨",
  "⟩",
  "⍽",
  "⇥",
  "↵",
  "#",
  "# ",
  "-",
  "- ",
  "|",
  " | ",
  "¶",
  " ¶ ",
  "{",
  "}",
  "{+}",
  "^",
  "!",
  "1",
  ".",
  ",",
  NBSP,
  "⟨merged⟩",
];
const ATOMS = [
  "⟦fn 1⟧",
  "⟦en 2⟧",
  '⟦field PAGE: "4"⟧',
  '⟦picture "Seal", alt text "A seal on a rock"⟧',
  '⟦hidden text: "x * [y]"⟧',
  "⟦page break⟧",
  '⟦control "Ivo Saar"⟧',
  "⟦symbol F0E0 Wingdings⟧",
];
const TARGETS = [
  "https://tolvey.example/appeals",
  "#appeals",
  "https://x.example/a b",
  "a)b(c",
  "(paren",
];
const MARKS: readonly Mark[] = ["b", "i", "u", "s", "sup", "sub"];

const text = fc
  .array(fc.constantFrom(...PIECES), { minLength: 1, maxLength: 10 })
  .map((p) => p.join(""));
const marks = fc.subarray([...MARKS]);
const textToken: fc.Arbitrary<InlineToken> = fc
  .record({ text, marks })
  .map((r) => ({ t: "text", ...r }));
const token: fc.Arbitrary<InlineToken> = fc.oneof(
  { weight: 6, arbitrary: textToken },
  {
    weight: 1,
    arbitrary: fc
      .constantFrom(...ATOMS)
      .map((t): InlineToken => ({ t: "atom", atom: "control", token: t })),
  },
  { weight: 1, arbitrary: fc.constant<InlineToken>({ t: "tab" }) },
  { weight: 1, arbitrary: fc.constant<InlineToken>({ t: "line_break" }) },
  {
    weight: 1,
    arbitrary: fc
      .record({
        target: fc.constantFrom(...TARGETS),
        children: fc.array(textToken, { minLength: 1, maxLength: 2 }),
      })
      .map((r): InlineToken => ({ t: "link", ...r })),
  },
);

export interface Drawn {
  readonly block: TextBlock;
  readonly styleMarks: readonly Mark[];
}

/** A text block of any kind, its tokens drawn from the pieces above, and the marks its style gives. */
export const drawnBlock: fc.Arbitrary<Drawn> = fc
  .record({
    inline: fc.array(token, { maxLength: 6 }),
    kind: fc.constantFrom("paragraph", "heading", "list_item"),
    level: fc.integer({ min: 0, max: 2 }),
    label: fc.constantFrom(null, "1.", "(a)", "•", "iv."),
    style: fc.constantFrom("Normal", "Quote"),
    styleMarks: fc.constantFrom<readonly Mark[]>([], ["b"], ["i"]),
  })
  .map(({ inline, kind, level, label, style, styleMarks }) => {
    const list = kind === "paragraph" || label === null ? null : { listId: 1, level, label };
    const block = textBlock("k3f9am", inline, {
      kind,
      headingLevel: kind === "heading" ? level + 1 : null,
      list: kind === "list_item" && list === null ? { listId: 1, level, label: null } : list,
      style,
    });
    return { block, styleMarks };
  });
