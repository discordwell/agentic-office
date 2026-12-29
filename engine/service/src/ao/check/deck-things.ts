// What a deck holds, slide by slide, as the check compares two of them: pictures, charts, tables, boxes of words, notes,
// comments, animations, links, slide numbers, and whether a slide is hidden.
import { plainText } from "../../core/pieces/text.ts";
import type { TextBody } from "../../core/pml/index.ts";

const spaced = (t: string): string => t.replace(/\s+/gu, " ").trim();
/** The words of a text, in one line, without its fields. */
export const bodyWords = (b: TextBody | null): string => spaced((b?.paragraphs ?? []).map(plainText).join(" ").replace(/⟦[^⟧]*⟧|↵/gu, " "));
