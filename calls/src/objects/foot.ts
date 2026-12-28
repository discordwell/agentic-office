// A new footnote or endnote: the words of a line that its mark stands after, and its own words. Word numbers it by its
// place, and the notes after it count on.
import { typedLines, type TypedLines } from "@agentic-office/service/folder";
import type { DocOp } from "@agentic-office/types";
import { wordsAt } from "../comments.ts";
import type { Written } from "../edits.ts";
import type { Laid, Layout } from "../layout.ts";
import { sentence } from "../said.ts";
import type { Session } from "../session.ts";
import type { Asked } from "./asked.ts";
import { Unwritten, type Draft } from "./draft.ts";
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

export function noteAsked(edit: number, e: Given, { lines }: Layout): Read<AskedNote> {
  const kind = e["footnote"] === undefined ? ("en" as const) : ("fn" as const);
  const { footnote, endnote, text, on, nth } = e;
  const name = footnote ?? endnote;
  if (!only(e, [kind === "fn" ? "footnote" : "endnote", "text", "on", "nth"]) || typeof name !== "string" || typeof text !== "string") return no("edit_unread", FORMS);
  if (on !== undefined && (typeof on !== "string" || on.trim() === "")) return no("edit_unread", FORMS);
  if (nth !== undefined && (on === undefined || !(typeof nth === "number" && Number.isInteger(nth) && nth > 0))) return no("edit_unread", FORMS);
  if (UNHELD.test(text)) return no("text_unread", "`text` holds a character that no Word file can.");
  if (text.trim() === "") return no("text_empty", "A note has words.");
  const line = lines.find((l) => l.line === name);
  if (line === undefined) return no("line_unknown", `The file has no line ${name}.`);
  if (line.part !== "body") return no("no_note_here", `The line ${line.line} is ${line.part === "header" || line.part === "footer" ? `in a ${line.part}` : "a note itself"}, where Word has no notes: name a line of the body.`);
  const typed = typedLines(text.replace(/\r\n?/gu, "\n"), null);
  if (!typed.ok) return no(typed.code, sentence(typed.said));
  if (typed.formats.some((op) => op.op === "set_paragraph" || op.op === "set_style")) return no("not_words", "A note's paragraphs look as the file's notes do: give its words without a [ ] before them. Bold, italic and links can be in it.");
  return { ok: true, value: { k: "note", edit, kind, line, on, nth, typed } };
}

/** The new notes, each after the words as the other edits, and the notes before it, leave them. */
export async function writeNotes(s: Session, draft: Draft, asked: readonly Asked[], { removed }: Pick<Written, "removed">): Promise<void> {
  for (const a of asked) {
    if (a.k !== "note") continue;
    if (draft.receipts.length > 0) await s.folder.relaid();
    const at = wordsAt({ blockOf: s.folder.blockOf, takenOut: (l) => removed.has(l) }, a.line, a.on, a.nth, "a note");
    if ("code" in at) throw new Unwritten({ edit: a.edit, ...at });
    // The engine makes a note of plain words: those with marks take the place of one that stands for them.
    const blocks = a.typed.blocks.map(({ text = "", marks }) => ({ text: marks === undefined ? text : STAND_IN }));
    const op = { edit: a.edit, op: { op: "insert_note", ...at, kind: a.kind, blocks } satisfies DocOp };
    const made = ((await draft.write([op])).get(op) ?? []).filter((x) => x !== at.anchor);
    for (const [k, { text = "", marks }] of a.typed.blocks.entries()) {
      const anchor = made[k];
      if (anchor === undefined) continue;
      draft.by.set(anchor, a.edit);
      if (marks !== undefined) await draft.write([{ edit: a.edit, op: { op: "replace_text", anchor, expect: STAND_IN, replace: text, marks } }]);
    }
    for (const op of a.typed.formats) {
      const anchor = "anchor" in op ? made[Number(op.anchor.slice(1))] : undefined;
      if (anchor !== undefined) await draft.write([{ edit: a.edit, op: { ...op, anchor } as DocOp }]);
    }
  }
}
