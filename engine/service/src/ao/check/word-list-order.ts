// A new entry of a Word file that stands outside the alphabet its list is in: a word defined after the last of them, a
// row put under a table of names.
import type { Place } from "../stale/places.ts";
import { outOfOrder } from "./list-order.ts";
import { cut, type Finding } from "./things.ts";
import { wordReadPlaces } from "./word-places.ts";
import type { TextPara, WordRead } from "./word-read.ts";
import { wordsOf } from "./word-words.ts";

const QUOTED = /^["“„«]([^"”“»]{2,60})["”“»]/u;
/** A line of a program's data shown in the text, `"berth": 4,`, which defines nothing. */
const OF_DATA = /^"[^"]*"\s*:\s*(?:["{[\d-]|(?:true|false|null)(?!\p{L}))/u;
/** The word a paragraph defines: in bold or in quotes at its start, with what it means after it. */
function termOf(p: TextPara): string | null {
  if (p.cell || p.heading !== null || p.said === "" || OF_DATA.test(p.said)) return null;
  const quoted = QUOTED.exec(p.said)?.[1];
  if (quoted !== undefined) return quoted;
  const words = wordsOf(p);
  const n = words.findIndex((w) => !w.look.bold);
  return n < 1 || n > 6 ? null : words.slice(0, n).map((w) => w.text).join(" ").replace(/[:.,–—-]+$/u, "");
}

const rowsOf = (r: WordRead): Place[] => wordReadPlaces(r).filter((p) => p.kind === "row" && p.text !== p.under);
/** Whether the new rows of a table stand at its end as a part of their own, alike in a cell that no other row has so: two substitutes under the members. */
function areApart(old: readonly Place[], own: readonly Place[]): boolean {
  const stood = new Set(old.map((p) => p.text));
  const news = own.slice(own.findLastIndex((p) => stood.has(p.text)) + 1);
  return news.length > 1 && own.every((p) => stood.has(p.text) || news.includes(p)) && news[0]?.cells?.some((c, k) => k > 0 && c !== "" && news.every((p) => p.cells?.[k] === c) && !old.some((p) => p.cells?.[k] === c)) === true;
}

/** The defined words under each heading, and the first cells of each table's rows, by what tells which list each is. */
function listsOf(r: WordRead): Map<string, string[]> {
  const out = new Map<string, string[]>();
  const put = (key: string, entry: string): void => { out.set(key, [...(out.get(key) ?? []), entry]); };
  let under = "";
  for (const p of r.paras) {
    if (p.heading !== null) under = p.said;
    const term = termOf(p);
    if (term !== null) put(`terms ${under}`, term);
  }
  for (const p of rowsOf(r)) put(`table ${p.under ?? ""}`, p.cells?.[0] ?? "");
  return out;
}

export function listOrder(was: WordRead, now: WordRead): Finding[] {
  const lists = listsOf(now);
  const under = (r: WordRead, key: string): Place[] => rowsOf(r).filter((p) => key === `table ${p.under ?? ""}`);
  return [...listsOf(was)].flatMap(([key, old]) => {
    const off = outOfOrder(old, lists.get(key) ?? []);
    return off.length === 0 || areApart(under(was, key), under(now, key)) ? [] : off.map((o): Finding => ({
      key: `list order ${o.entry}`,
      at: key.startsWith("table") ? "a table" : "the text",
      seen: `"${cut(o.entry, 40)}" is put ${o.after === null ? "first" : `after "${cut(o.after, 40)}"`} in a list that was in the order of the alphabet`,
      fix: o.before === null ? "Put it last" : `Put it before "${cut(o.before, 40)}"`,
      rank: 3,
    }));
  });
}
