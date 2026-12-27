// A day written in another order than its place asks for: "2031-05-01" or "05/31/2031" beside "First day (dd/mm/yyyy)".
// Whoever reads it by the form's words takes it for another day, or for none. "05/01/2031" may be either, and is passed
// over.
import type { OpenDocument } from "@agentic-office/contracts";
import { cut, type Finding } from "./things.ts";
import { wordRead } from "./word-read.ts";
import { tableRows } from "./word-tokens.ts";

type Part = "day" | "month" | "year";

/** "dd/mm/yyyy", "MM-DD-YY", "TT.MM.JJJJ", "jj/mm/aaaa". */
const ASKED = /(?<!\p{L})(d{1,2}|m{1,2}|y{4}|yy|t{1,2}|j{4}|jj|a{4})\s?([/.\- ])\s?(d{1,2}|m{1,2}|t{1,2}|jj)\s?\2\s?(d{1,2}|m{1,2}|y{4}|yy|t{1,2}|j{4}|jj|a{4})(?!\p{L})/iu;
const DAY = /(?<![\d/.-])(\d{1,4})([/.-])(\d{1,2})\2(\d{1,4})(?![\d/.-]*\d)/gu;

const partOf = (letters: string): Part => (/^[dt]/iu.test(letters) || /^jj$/iu.test(letters) ? "day" : /^m/iu.test(letters) ? "month" : "year");

export interface AskedDay {
  /** The form's own words for the order. */
  readonly asks: string;
  readonly says: string;
}

/** The days in `answer` that cannot be read in the order that `words` ask for. */
export function daysTurned(words: string, answer: string): AskedDay[] {
  const [asks = "", a = "", , b = "", c = ""] = ASKED.exec(words) ?? [];
  const order = [a, b, c].map(partOf);
  if (asks === "" || new Set(order).size < 3) return [];
  return [...answer.matchAll(DAY)].flatMap(([says, x = "", , y = "", z = ""]): AskedDay[] => {
    const parts = [x, y, z];
    const at = (part: Part): string => parts[order.indexOf(part)] ?? "";
    const year = parts.findIndex((p) => p.length === 4);
    const isTurned = year >= 0 ? order[year] !== "year" || (Number(at("month")) > 12 && Number(at("day")) <= 12) : parts.every((p) => p.length <= 2) && Number(at("month")) > 12 && Number(at("day")) <= 12;
    return isTurned ? [{ asks: asks.trim(), says }] : [];
  });
}

/** A paragraph that is a line of a form: its question and its answer. */
const LINE = 160;

/** The days of a Word form's lines, rows and columns that stand in another order than the words beside or over them ask for. */
export function daysTurnedIn(doc: OpenDocument): Finding[] {
  const lines = wordRead(doc).paras.flatMap((p) => (p.cell || p.said.length > LINE ? [] : daysTurned(p.said, p.said).map((d) => ({ ...d, line: p.said }))));
  const cells = tableRows(doc).flatMap(([head = [], ...body]) => {
    const beside = [head, ...body].flatMap((row) => row.flatMap((words, k) => row.slice(k + 1).flatMap((answer) => daysTurned(words, answer))).map((d) => ({ ...d, line: row.map((c) => c.trim()).filter((c) => c !== "").join(" | ") })));
    const under = body.flatMap((row) => row.flatMap((answer, k) => daysTurned(head.length === row.length ? (head[k] ?? "") : "", answer).map((d) => ({ ...d, line: row.map((c) => c.trim()).filter((c) => c !== "").join(" | ") }))));
    return [...beside, ...under];
  });
  const each = new Map([...lines, ...cells].map((d) => [`${d.line} ${d.says}`, d] as const));
  return [...each.values()].map(({ asks, says, line }) => ({
    key: `day turned ${line} ${says}`,
    at: `the line "${cut(line)}"`,
    seen: `"${says}" stands there, where the form asks for ${asks}`,
    fix: "Write the day in that order",
    rank: 1,
  }));
}
