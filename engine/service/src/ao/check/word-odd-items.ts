// Two slips of a script at a list of a Word file. It takes the words out of an item and leaves the paragraph, which goes
// on showing its bullet or its number with nothing behind it. And it sets a line among the items as a plain one with
// "4." or "•" typed before its words, where the list counts by itself.
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, some, type Finding } from "./things.ts";
import { wordRead, type TextPara, type WordRead } from "./word-read.ts";
import { typedBullets } from "./word-typed-bullets.ts";

const isItem = (p: TextPara | undefined): p is TextPara & { readonly label: string } => p !== undefined && (p.label ?? "").trim() !== "" && p.heading === null;
/** Nothing stands in it, no picture and no words that a change strikes out. */
const isBare = (p: TextPara): boolean => p.said === "" && p.para.mark === null && p.para.pieces.every((x) => x.k === "mark" || (x.k === "text" && x.text.trim() === ""));

/** The items that hold nothing, each with the one beside it that holds words; a list with none such is one to fill in. */
function bareItems({ paras }: WordRead): { readonly item: TextPara & { readonly label: string }; readonly beside: string }[] {
  return paras.flatMap((p, k) => {
    if (!isItem(p) || !isBare(p)) return [];
    const beside = [paras[k - 1], paras[k + 1]].find((x) => isItem(x) && x.said !== "" && x.cell === p.cell && x.para.styleId === p.para.styleId);
    return beside === undefined ? [] : [{ item: p, beside: beside.said }];
  });
}

const BULLET = /^[•●▪◦‣■○]$/u;
/** A typed bullet or number before a line's words: "•", "4.", "(4)", "b)". */
const TYPED = /^([•●▪◦‣■○])\s*\S|^(\(?(?:\d{1,2}|[a-z])[.)])\s+\S/u;
const typedAt = (p: TextPara): string | null => (p.heading !== null || p.cell || (p.label ?? "").trim() !== "" ? null : (TYPED.exec(p.said)?.slice(1).find((x) => x !== undefined) ?? null));
/** Its number, or its letter's place; null for a bullet or a number of several parts. */
function countOf(label: string): number | null {
  const [, digits, letter] = /^\(?(?:(\d{1,2})|([a-z]))[.)]$/u.exec(label.trim()) ?? [];
  return digits !== undefined ? Number(digits) : letter !== undefined ? letter.charCodeAt(0) - 96 : null;
}
/** Whether a typed mark is of the kind the item shows. */
const isAlike = (typed: string, label: string): boolean =>
  BULLET.test(typed) ? countOf(label) === null && !/[\p{L}\p{N}]/u.test(label) : countOf(label) !== null && /\d/u.test(typed) === /\d/u.test(label);

interface TypedItem {
  readonly line: TextPara;
  readonly typed: string;
  readonly item: TextPara;
}
/** The lines typed like an item between two of a list, or right behind its last one as its next. */
function typedItems({ paras }: WordRead): TypedItem[] {
  const lines = paras.filter((p) => p.said !== "");
  return lines.flatMap((line, k): TypedItem[] => {
    const [typed, before, after] = [typedAt(line), lines[k - 1], lines[k + 1]];
    if (typed === null || !isItem(before) || before.cell || !isAlike(typed, before.label)) return [];
    const isNext = BULLET.test(typed) || countOf(typed) === (countOf(before.label) ?? 0) + 1;
    return isNext || (isItem(after) && isAlike(typed, after.label)) ? [{ line, typed, item: before }] : [];
  });
}

function bareSaid(was: WordRead, now: WordRead): Finding[] {
  const bare = bareItems(was).length > 0 ? [] : bareItems(now);
  const [first] = bare;
  if (first === undefined) return [];
  const one = bare.length === 1;
  const mark = countOf(first.item.label) === null ? "bullet" : `number, "${first.item.label.trim()}",`;
  return [
    {
      key: `bare items ${bare.map((b) => b.beside.slice(0, 40)).join("|")}`,
      at: `the list with ${some(bare.map((b) => `"${cut(b.beside, 40)}"`))}`,
      seen: one ? `the item next to that one holds no words now and shows its ${mark} alone` : `${bare.length} items next to those hold no words now and show their bullets or numbers alone`,
      fix: `Take ${one ? "its paragraph" : "their paragraphs"} out too (python-docx: p._p.getparent().remove(p._p))`,
      rank: 1,
    },
  ];
}

function typedSaid(was: WordRead, now: WordRead): Finding[] {
  // A file that had such a line before keeps its way; long lines with typed bullets have a line of their own.
  if (was.paras.some((p) => typedAt(p) !== null)) return [];
  const isTold = typedBullets(now.doc).length > 0;
  const typed = typedItems(now).filter((t) => !isTold || !BULLET.test(t.typed));
  const [first] = typed;
  if (first === undefined) return [];
  const one = typed.length === 1;
  return [
    {
      key: `typed items ${typed.map((t) => t.line.said.slice(0, 40)).join("|")}`,
      at: "the text",
      seen: `${one ? `a line of a list has its "${first.typed}" typed` : `${typed.length} lines of a list have their numbers or bullets typed`}, where the items beside ${one ? "it" : "them"} get theirs from the list: ${some(typed.map((t) => `"${cut(t.line.said, 40)}"`))}`,
      fix: `Take the typed mark${one ? "" : "s"} out and give the line${one ? "" : "s"} the style and the w:numPr of "${cut(first.item.said, 40)}"`,
      rank: 1,
    },
  ];
}

export function oddItems(before: OpenDocument, after: OpenDocument): Finding[] {
  const [was, now] = [wordRead(before), wordRead(after)];
  return [...bareSaid(was, now), ...typedSaid(was, now)];
}
