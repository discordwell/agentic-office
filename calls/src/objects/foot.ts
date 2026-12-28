// A new footnote or endnote: the words of a line that its mark stands after, and its own words. Word numbers it by its
// place, and the notes after it count on.
import { expectSpans } from "@agentic-office/service/core";
import type { TypedLines } from "@agentic-office/service/folder";
import type { DocOp } from "@agentic-office/types";
import { wordsAt, type WordsAt } from "../comments.ts";
import type { Written } from "../edits.ts";
import type { Laid, Layout } from "../layout.ts";
import { sentence } from "../said.ts";
import type { Session } from "../session.ts";
import type { Asked } from "./asked.ts";
import { Unwritten, type Draft, type Op } from "./draft.ts";
import { typedIn } from "./typed.ts";
import { no, only, UNHELD, type Given, type Read } from "./unread.ts";

export interface AskedNote {
  readonly k: "note";
  readonly edit: number;
  readonly kind: "fn" | "en";
  readonly line: Laid;
  readonly on: string | undefined;
  readonly nth: number | undefined;
  readonly typed: Extract<TypedLines, { ok: true }>;
}

const FORMS = "An edit for a new note is { footnote: line, text, on?, nth? } or { endnote: line, text, on?, nth? }: its mark goes after the words `on` of the line, the `nth` of them from 1, or after all of them.";

const STAND_IN = "…";

export function noteAsked(edit: number, e: Given, layout: Layout): Read<AskedNote> {
  const kind = e["footnote"] === undefined ? ("en" as const) : ("fn" as const);
  const { footnote, endnote, text, on, nth } = e;
  const name = footnote ?? endnote;
  if (!only(e, [kind === "fn" ? "footnote" : "endnote", "text", "on", "nth"]) || typeof name !== "string" || typeof text !== "string") return no("edit_unread", FORMS);
  if (on !== undefined && (typeof on !== "string" || on.trim() === "")) return no("edit_unread", FORMS);
  if (nth !== undefined && (on === undefined || !(typeof nth === "number" && Number.isInteger(nth) && nth > 0))) return no("edit_unread", FORMS);
  if (UNHELD.test(text)) return no("text_unread", "`text` holds a character that no Word file can.");
  if (text.trim() === "") return no("text_empty", "A note has words.");
  const line = layout.lines.find((l) => l.line === name);
  if (line === undefined) return no("line_unknown", `The file has no line ${name}.`);
  if (line.part !== "body") return no("no_note_here", `The line ${line.line} is ${line.part === "header" || line.part === "footer" ? `in a ${line.part}` : "a note itself"}, where Word has no notes: name a line of the body.`);
  const typed = typedIn(text.trim(), layout);
  if (!typed.ok) return no(typed.code, sentence(typed.said));
  if (typed.formats.some((op) => op.op === "set_paragraph" || op.op === "set_style")) return no("not_words", "A note's paragraphs look as the file's notes do: give its words without a [ ] before them. Bold, italic and links can be in it.");
  return { ok: true, value: { k: "note", edit, kind, line, on, nth, typed } };
}

/** The new notes in one batch, each after the words as the other edits leave them, and those after the same words in the order of the edits. */
export async function writeNotes(s: Session, draft: Draft, asked: readonly Asked[], { removed }: Pick<Written, "removed">): Promise<void> {
  const notes = asked.flatMap((a) => (a.k === "note" ? [a] : []));
  if (notes.length === 0) return;
  if (draft.receipts.length > 0) await s.folder.relaid();
  const ops = notes.map((a) => {
    const at = wordsAt({ blockOf: s.folder.blockOf, takenOut: (l) => removed.has(l) }, a.line, a.on, a.nth, "a note");
    if ("code" in at) throw new Unwritten({ edit: a.edit, ...at });
    // The engine makes a note of plain words: those with marks take the place of one that stands for them.
    const blocks = a.typed.blocks.map(({ text = "", marks }) => ({ text: marks === undefined ? text : STAND_IN }));
    return { edit: a.edit, op: { op: "insert_note", ...afterMarks(s, at), kind: a.kind, blocks } satisfies DocOp };
  });
  const written = await draft.write(ops);
  const words: Op[] = [];
  /** The first look of each note's words, then the second: two of one paragraph are of two batches. */
  const looks: Op[][] = [];
  notes.forEach(({ edit, typed }, i) => {
    const op = ops[i];
    const made = op === undefined ? [] : (written.get(op) ?? []).filter((x) => x !== op.op.anchor);
    for (const anchor of made) draft.mark(anchor, edit);
    typed.blocks.forEach(({ text = "", marks }, k) => {
      const anchor = made[k];
      if (anchor !== undefined && marks !== undefined) words.push({ edit, op: { op: "replace_text", anchor, expect: STAND_IN, replace: text, marks } });
    });
    typed.formats.forEach((f, k) => {
      const anchor = "anchor" in f ? made[Number(f.anchor.slice(1))] : undefined;
      if (anchor !== undefined) (looks[k] ??= []).push({ edit, op: { ...f, anchor } as DocOp });
    });
  });
  await draft.write(words);
  for (const some of looks) await draft.write(some);
}

/** The words with the marks of the notes that stand right after them, so that a new one's comes after those. */
function afterMarks({ folder }: Session, at: WordsAt): WordsAt {
  const block = folder.blockOf(at.anchor)?.block;
  if (block === undefined || !("text" in block)) return at;
  const { text } = block;
  const span = expectSpans(text, at.expect, at.exact === true)[(at.occurrence ?? 1) - 1];
  const [marks] = span === undefined ? [] : (/^(?:⟦(?:fn|en) \d+⟧)+/u.exec(text.slice(span.to)) ?? []);
  if (span === undefined || marks === undefined) return at;
  const expect = text.slice(span.from, span.to + marks.length);
  return { anchor: at.anchor, expect, exact: true, occurrence: expectSpans(text, expect, true).findIndex((x) => x.from === span.from) + 1 };
}
