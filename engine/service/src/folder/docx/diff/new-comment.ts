// A new comment a ↳ line asks for, on words it quotes of the line above it: the place of those words the line's number
// names (`on "a fee" #2`), the cell paragraph of a row that holds it, or words a deletion strikes (struck.ts).
import type { FolderLine } from "@agentic-office/contracts/folder";
import { matchText, tokensMatchText } from "@agentic-office/contracts/marks";
import type { AnchorId, DocOp, RevisionKey } from "@agentic-office/types";
import { expectSpans } from "../../../core/ops/index.ts";
import type { AttachFact } from "../parse/attach.ts";
import type { BaseView } from "./base.ts";
import type { Parts } from "./cells.ts";
import type { CellPart } from "./collect.ts";
import { quotesRejected } from "./rejected-words.ts";
import { struckTarget } from "./struck.ts";

/** What a ↳ line asks for. */
export type Asked =
  | { readonly k: "restored" }
  | { readonly k: "op"; readonly op: DocOp }
  /** The op rides on the insert of a new cell paragraph the same save makes (cells.ts CellPart). */
  | { readonly k: "rides" }
  | {
      readonly k: "cannot";
      readonly kind: DocOp["op"];
      readonly said: string;
      readonly instead: string | null;
    };

export const RESTORED: Asked = { k: "restored" };
export const cannotBuild = (kind: DocOp["op"], said: string, instead: string | null = null): Asked => ({
  k: "cannot",
  kind,
  said,
  instead,
});

type NewComment = Extract<AttachFact, { k: "new_comment" }>;

export const addComment = (
  anchor: AnchorId,
  expect: string,
  { nth, text }: { readonly nth?: number | undefined; readonly text: string },
): Extract<DocOp, { op: "add_comment" }> => ({
  op: "add_comment",
  anchor,
  expect,
  ...(nth === undefined ? {} : { occurrence: nth }),
  text,
});

const placesIn = (text: string, expect: string): number => expectSpans(text, expect, false).length;

/** Whether `text` holds the words, at as many places as the number after the quote asks for. */
export const holdsIt = (text: string, expect: string, nth: number | undefined): boolean =>
  nth === undefined ? text.includes(expect) : placesIn(text, expect) >= nth;

/** The paragraph, by cell and by place in it, that holds the `nth` place of the words along a row, counted in it. */
export function placeInRow(
  cells: readonly (readonly string[])[],
  expect: string,
  nth: number | undefined,
): { readonly cell: number; readonly para: number; readonly nth: number | undefined } | null {
  let left = nth;
  for (const [cell, paras] of cells.entries())
    for (const [para, text] of paras.entries()) {
      if (holdsIt(text, expect, left)) return { cell, para, nth: left };
      if (left !== undefined) left -= placesIn(text, expect);
    }
  return null;
}

/**
 * Where a comment on `expect` under a row goes: the agent's cell paragraph that holds the words, as diffCell placed it,
 * since a rebuilt cell's base paragraph may be one the same save deletes; else, for a row the save leaves as it was,
 * the paragraph its {anchor} names or the one at its place; null for none.
 */
function commentCell(
  cells: readonly (readonly AnchorId[])[],
  now: Extract<FolderLine, { kind: "row" }>,
  { cell, para }: { readonly cell: number; readonly para: number },
  parts: Parts | undefined,
): CellPart | null {
  const placed = parts?.[cell]?.[para];
  if (placed !== undefined && placed !== null) return placed;
  const anchors = cells[cell] ?? [];
  const named = now.ids?.[cell]?.[para] ?? null;
  const at =
    named !== null && anchors.includes(named)
      ? named
      : para === 0 || anchors.length === (now.cells[cell] ?? []).length
        ? anchors[para]
        : undefined;
  return at === undefined ? null : { anchor: at };
}

/** The line's words, a row's by cell and paragraph; none for a line the save takes out. */
function wordsNow(now: FolderLine | undefined): string[][] {
  if (now?.kind === "block") return [[tokensMatchText(now.text)]];
  return now?.kind === "row" ? now.cells.map((c) => c.map(tokensMatchText)) : [];
}

/** Why no comment goes on a place of words the line holds at fewer; null where it holds as many, or none of them. */
function noSuchPlace(words: readonly (readonly string[])[], expect: string, { quote, nth }: NewComment): string | null {
  const n = words.flat().reduce((sum, t) => sum + placesIn(t, expect), 0);
  if (nth === undefined || n === 0 || n >= nth) return null;
  return n === 1
    ? `"${quote}" is in this line once, so it has no #${nth}: take the #${nth} out, or quote the words you mean.`
    : `"${quote}" is in this line ${n} times, so it has no #${nth}: write the number of the one you mean, #1 to #${n}, from the line's start.`;
}

/**
 * A new comment: on the anchored line above it, on the row's cell paragraph that holds the words, or on words a
 * deletion strikes. `kept`: the base anchors the agent's lines keep. `rejected`: the keys of the changes this save
 * rejects, whose insertions' words take no comment (rejected-words.ts).
 */
export function newComment(
  view: BaseView,
  kept: ReadonlySet<string>,
  owner: AnchorId | null,
  fact: NewComment,
  rejected: ReadonlySet<RevisionKey>,
  now?: FolderLine,
  parts?: Parts,
): Asked {
  const { quote, nth, text } = fact;
  const expect = matchText(quote);
  const held = owner === null ? undefined : view.base.blocks.get(owner);
  // A new line's comments ride on its insert (attach.ts carried): one left here quotes words the line above does not hold.
  if (owner === null || held === undefined)
    return cannotBuild(
      "add_comment",
      `A comment quotes words of the line just above it, and that line does not hold "${quote}"${nth === undefined ? "" : ` #${nth}`}, or is a row of a new table, which takes a comment once a save has made the table: save, then add the comment under its row.`,
    );
  const words = wordsNow(now);
  const none = noSuchPlace(words, expect, fact);
  if (none !== null) return cannotBuild("add_comment", none);
  const out = "text" in held.block ? quotesRejected(held.block, rejected, quote, expect) : null;
  if (out !== null) return cannotBuild("add_comment", out);
  const entry = view.entries.get(owner);
  const struck = entry === undefined ? null : struckTarget(view, kept, entry, now, quote, expect);
  if (struck?.k === "refused") return cannotBuild("add_comment", struck.said);
  if (struck?.k === "on") return { k: "op", op: addComment(struck.anchor, expect, fact) };
  if ("text" in held.block) return { k: "op", op: addComment(owner, expect, fact) };
  const place = now?.kind === "row" ? placeInRow(words, expect, nth) : null;
  const part = place === null || now?.kind !== "row" ? null : commentCell(held.cells ?? [], now, place, parts);
  const own = { nth: place === null ? nth : place.nth, text };
  if (part !== null && "formats" in part) {
    part.formats.push(addComment(part.self, expect, own));
    return { k: "rides" };
  }
  const cell =
    part?.anchor ??
    (held.cells ?? []).flat().find((a) => {
      const b = view.base.blocks.get(a)?.block;
      return b !== undefined && "text" in b && b.text.includes(expect);
    });
  const into = cell === undefined ? undefined : view.base.blocks.get(cell)?.block;
  const outOfCell = into !== undefined && "text" in into ? quotesRejected(into, rejected, quote, expect) : null;
  if (outOfCell !== null) return cannotBuild("add_comment", outOfCell);
  if (cell !== undefined) return { k: "op", op: addComment(cell, expect, own) };
  return cannotBuild(
    "add_comment",
    held.block.kind === "row"
      ? `No cell paragraph of this row the file has holds "${quote}"; a comment quotes the words of one cell, and words in a new paragraph of a cell take a comment once a save has made it: save, then add the comment.`
      : "This line holds no words a comment can quote; write the comment under a paragraph, a heading, a list item or a row.",
  );
}
