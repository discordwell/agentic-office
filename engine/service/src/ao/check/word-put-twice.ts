// What a change put into a Word file twice, as a script leaves it that ran once more on what it had written: lines of its
// text that stand there again right after themselves, rows of a table where no two were alike, a comment on the same
// paragraph, and the marks of one comment in a row that was copied. A form's lines with blanks, for one person after
// another, are meant to be the same, and so is a sheet of many like tickets.
import type { OpenDocument } from "@agentic-office/contracts";
import type { Piece, WBlock, WPara, WTable } from "../../core/index.ts";
import { commentText } from "../../core/projection/blocks.ts";
import { datesIn } from "../stale/dates.ts";
import { clocksIn } from "../stale/in-step.ts";
import { isToCome } from "./still-to-come.ts";
import { cut, some, type Finding } from "./things.ts";
import { wordRead, type TextPara, type WordRead } from "./word-read.ts";
import { allWords } from "./word-tokens.ts";

/** Words of a sentence, which nobody writes twice in a row. */
const SENTENCE = 8;
/** The most lines that are looked for once more, and the times they may stand there and not be meant. */
const LINES = 60;
const TIMES = 3;
/** Rows of a table by which one of its columns is known to tell them apart. */
const ROWS = 3;
/** Fewer words of a comment tell nothing. */
const COMMENT = 3;

const BLANK = /_{3}|\.{5}|…{2}|[☐□◻]/u;
const STRUCK: ReadonlySet<string> = new Set(["del", "moveFrom"]);

/** A line of the text, or a table, as it is held against others; one without a sign is like none. */
interface Unit {
  readonly sign: string | null;
  readonly words: string;
  /** Whether it alone says that the lines round it were not meant to come again. */
  readonly tells: boolean;
  readonly blank: boolean;
}

const pieces = (ps: readonly Piece[]): Piece[] => ps.flatMap((p) => [p, ...(p.k === "link" || p.k === "control" ? pieces(p.children) : [])]);
const isStruck = (p: WPara): boolean => STRUCK.has(p.mark?.kind ?? "") || pieces(p.pieces).some((x) => "revs" in x && x.revs.some((r) => STRUCK.has(r.kind)));

function unitOf(read: WordRead, b: WBlock): Unit[] {
  const body = read.view.wdoc.stories.find((s) => s.scope === "body");
  if (b.k === "tbl" && body !== undefined) {
    const cells = b.rows.flatMap((r) => r.cells.map((c) => allWords(body.named, c.at)));
    return [{ sign: `table ${cells.join("|")}`, words: cells.join(" "), tells: false, blank: cells.includes("") || cells.some((c) => BLANK.test(c)) }];
  }
  const p = b.k === "p" ? read.at.get(b.at) : undefined;
  if (p === undefined || b.k !== "p" || b.sect >= 0 || isStruck(b)) return [{ sign: null, words: "", tells: false, blank: false }];
  const things = pieces(b.pieces).filter((x) => x.k === "object").length;
  if (p.said === "" && things === 0) return [];
  const tells = p.heading !== null || (p.said.split(" ").length >= SENTENCE && things === 0);
  return [{ sign: [p.heading ?? "", p.body?.style ?? "", things, p.said].join("|"), words: p.said, tells: tells && p.said !== "", blank: BLANK.test(p.said) }];
}

interface Run {
  readonly from: number;
  readonly lines: number;
}

/** The lines that stand there again right after themselves. */
function runsIn(units: readonly Unit[]): Run[] {
  const same = (a: number, b: number): boolean => units[a]?.sign != null && units[a]?.sign === units[b]?.sign;
  const again = (from: number, lines: number, by: number): boolean => Array.from({ length: lines }, (_, k) => from + k).every((k) => same(k, k + by));
  const out: Run[] = [];
  for (let from = 0; from < units.length; from++) {
    const lines = Array.from({ length: LINES }, (_, k) => k + 1).find((n) => same(from, from + n) && again(from, n, n));
    if (lines === undefined) continue;
    let times = 2;
    while (again(from, lines, times * lines)) times++;
    const run = units.slice(from, from + lines);
    if (times <= TIMES && times * lines < units.length && run.some((u) => u.tells) && !run.some((u) => u.blank)) out.push({ from, lines });
    from += times * lines - 1;
  }
  return out;
}

const unitsOf = (read: WordRead): Unit[] => (read.view.wdoc.stories.find((s) => s.scope === "body")?.blocks ?? []).flatMap((b) => unitOf(read, b));
const counted = (xs: readonly string[]): ReadonlyMap<string, number> => new Map([...Map.groupBy(xs, (x) => x)].map(([x, all]) => [x, all.length] as const));

function linesTwice(was: WordRead, now: WordRead): Finding[] {
  const [before, units] = [unitsOf(was), unitsOf(now)];
  const had = counted(before.flatMap((u) => u.sign ?? []));
  const has = counted(units.flatMap((u) => u.sign ?? []));
  const isNew = (u: Unit): boolean => u.sign !== null && (has.get(u.sign) ?? 0) > (had.get(u.sign) ?? 0);
  const runs = runsIn(units).filter((r) => units.slice(r.from, r.from + r.lines).filter((u) => u.tells).every(isNew));
  if (runs.length === 0 || runsIn(before).length > 0) return [];
  return runs.map(({ from, lines }) => ({
    key: `put twice ${units[from]?.words ?? ""}`,
    at: `the text ("${cut(units[from]?.words ?? "")}")`,
    seen: `${lines === 1 ? "this line stands" : `this line and the ${lines === 2 ? "next" : `next ${lines - 1}`} stand`} there once more right after ${lines === 1 ? "itself" : "themselves"}`,
    fix: `Take the second ${lines === 1 ? "one" : "ones"} out`,
    rank: 1,
  }));
}

/** The numbered part that a line stands in, "Boat 2: gig, 8 m", by its name and its number. */
const PART = /^(\p{L}{3,}) (\d{1,3})(?![\p{L}\d])/u;
const partOf = (units: readonly Unit[], at: number): RegExpExecArray | null => PART.exec(units.slice(0, at).findLast((u) => PART.test(u.words))?.words ?? "");
/** Whether two lines stand in parts of one kind, each of which says what holds for its own boat. */
const areParts = (a: RegExpExecArray | null, b: RegExpExecArray | null): boolean => a !== null && b !== null && a[1] === b[1] && a[2] !== b[2];

/** The most sentences that stand in a second place and may each be a slip: more of them are a text for several readers. */
const FAR = 2;
/** A sentence of a text without any that came twice, which stands in a second place now, by itself. */
function linesFar(was: WordRead, now: WordRead): Finding[] {
  const [before, units] = [unitsOf(was), unitsOf(now)];
  const isSentence = (u: Unit | undefined): u is Unit & { sign: string } => u?.tells === true && u.sign !== null && !u.blank && /[.!?]["”’)]?$/u.test(u.words);
  const had = counted(before.filter(isSentence).map((u) => u.sign));
  if ([...had.values()].some((n) => n > 1)) return [];
  const places = [...Map.groupBy(units.flatMap((u, at) => (isSentence(u) ? [{ u, at }] : [])), ({ u }) => u.sign).values()].filter((all) => all.length > 1);
  if (places.length === 0 || places.length > FAR) return [];
  return places.flatMap((all): Finding[] => {
    const [first, second, ...more] = all;
    if (first === undefined || second === undefined || more.length > 0 || second.at - first.at < 2) return [];
    // Lines that came along with it are a part that was copied.
    if ([-1, 1].some((by) => units[first.at + by]?.sign != null && units[first.at + by]?.sign === units[second.at + by]?.sign)) return [];
    if (areParts(partOf(units, first.at), partOf(units, second.at))) return [];
    return [{
      key: `put twice far ${first.u.words}`,
      at: `the text ("${cut(first.u.words)}")`,
      seen: `this line stands in two places now, once more after "${cut(units[second.at - 1]?.words ?? "")}"`,
      fix: "Take one of the two out, or, if both are meant, leave them and name it in your reply",
      rank: 2,
    }];
  });
}

interface Rows {
  readonly head: string;
  readonly rows: readonly (readonly string[])[];
}
function rowsOf(read: WordRead): Rows[] {
  const body = read.view.wdoc.stories.find((s) => s.scope === "body");
  if (body === undefined) return [];
  return body.blocks.filter((b): b is WTable => b.k === "tbl").map((t) => {
    const [head = [], ...rows] = t.rows.filter((r) => !STRUCK.has(r.mark?.kind ?? "")).map((r) => r.cells.map((c) => allWords(body.named, c.at)));
    return { head: head.join(" | "), rows };
  });
}

const isWhen = (cell: string): boolean => datesIn(cell).length > 0 || clocksIn(cell).length > 0;
/** The first column of a table that told its rows apart; null for none, and for one of dates or beside them, as two like fares of one day are two. */
function apartBy(rows: Rows["rows"]): number | null {
  const by = rows.length < ROWS ? -1 : (rows[0] ?? []).findIndex((_, k) => rows.every((r) => (r[k] ?? "") !== "") && new Set(rows.map((r) => r[k])).size === rows.length);
  return by < 0 || rows.some((r) => r.slice(0, by + 1).some(isWhen)) ? null : by;
}

function rowsTwice(was: WordRead, now: WordRead): Finding[] {
  const olds = Map.groupBy(rowsOf(was), (t) => t.head);
  const news = Map.groupBy(rowsOf(now), (t) => t.head);
  return [...news].flatMap(([head, [table, ...others]]): Finding[] => {
    const [old, ...more] = olds.get(head) ?? [];
    if (head.replace(/[| ]/gu, "") === "" || table === undefined || old === undefined || others.length > 0 || more.length > 0) return [];
    const by = apartBy(old.rows);
    const isTold = (r: readonly string[]): boolean => by !== null && (r[by] ?? "") !== "" && !isToCome(r[by] ?? "", old.rows.map((o) => o[by] ?? ""));
    const rows = [...Map.groupBy(table.rows.filter((r) => isTold(r) && r.filter((c) => c !== "").length > 1), (r) => r.join(" | "))];
    const twice = rows.flatMap(([words, all]) => (all.length > 1 && !BLANK.test(words) ? [words] : []));
    if (twice.length === 0) return [];
    const one = twice.length === 1;
    return [
      {
        key: `put twice rows ${head}`,
        at: `the table "${cut(head)}"`,
        seen: `${one ? "a row stands" : `${twice.length} rows stand`} in it twice, where no two of its rows were the same: ${some(twice.map((w) => `"${cut(w)}"`))}`,
        fix: `Take ${one ? "one of the two" : "one of each two"} out`,
        rank: 1,
      },
    ];
  });
}

interface Said {
  readonly id: string;
  readonly words: string;
  readonly sign: string;
}
/** The comments by who says what on which paragraph. */
function commentsOf(read: WordRead): Said[] {
  const { wdoc } = read.view;
  const on = new Map(read.paras.flatMap((p) => pieces(p.para.pieces).flatMap((x) => (x.k === "mark" && x.mark === "comment_ref" ? [[x.id, p] as const] : []))));
  return [...wdoc.comments.values()].flatMap((c) => {
    const [words, para] = [commentText(wdoc, c.id), on.get(c.id)];
    return para === undefined || words.split(/\s+/u).length < COMMENT ? [] : [{ id: c.id, words, sign: [para.index, c.author, c.replyTo ?? "", words].join("|") }];
  });
}

function commentsTwice(was: WordRead, now: WordRead): Finding[] {
  const had = counted([...was.view.wdoc.comments.keys()].map((id) => commentText(was.view.wdoc, id)));
  const twice = [...Map.groupBy(commentsOf(now), (c) => c.sign).values()].filter((all) => all.length > 1 && all.length > (had.get(all[0]?.words ?? "") ?? 0));
  if (twice.length === 0) return [];
  const one = twice.length === 1;
  return [
    {
      key: "put twice comments",
      at: one ? `the comment "${cut(twice[0]?.[0]?.words ?? "")}"` : `${twice.length} comments`,
      seen: `${one ? "it stands twice" : "each stands twice"} on the same paragraph, by the same author${one ? "" : `: ${some(twice.map(([c]) => `"${cut(c?.words ?? "")}"`))}`}`,
      fix: `Take the second ${one ? "one" : "of each"} out, with its range and its mark in the text (w:id ${twice.flatMap((all) => all.slice(1).map((c) => c.id)).join(", ")})`,
      rank: 1,
    },
  ];
}

/** Where each comment is marked in the text, by its number. */
function marksOf(read: WordRead): Map<string, TextPara[]> {
  const all = read.paras.flatMap((p) => pieces(p.para.pieces).flatMap((x) => (x.k === "mark" && x.mark === "comment_ref" ? [{ id: x.id, p }] : [])));
  return new Map([...Map.groupBy(all, (m) => m.id)].map(([id, ms]) => [id, ms.map((m) => m.p)]));
}

/** Comments with one mark that the change left in a second place, as a copy of a row brings it along. */
function commentsCopied(was: WordRead, now: WordRead): Finding[] {
  const wordsOf = (read: WordRead, id: string): string => commentText(read.view.wdoc, id);
  const old = new Map([...marksOf(was)].map(([id, ps]) => [wordsOf(was, id), ps] as const));
  return [...marksOf(now)].flatMap(([id, ps]): Finding[] => {
    const words = wordsOf(now, id);
    const [first, second, ...more] = ps;
    const [home, ...others] = old.get(words) ?? [];
    if (first === undefined || second === undefined || more.length > 0 || home === undefined || others.length > 0) return [];
    if (first === second || ps.some((p) => p.said === "" || isStruck(p.para))) return [];
    const copies = ps.filter((p) => p.said !== home.said);
    const copy = copies.length === 1 ? copies[0] : undefined;
    return [
      {
        key: `comment copied ${id}`,
        at: `the comment "${cut(words)}"`,
        seen: `it is marked in two places now, on "${cut(first.said)}" and on "${cut(second.said)}"`,
        fix: `Take its range and its mark out of ${copy === undefined ? "one of the two" : `"${cut(copy.said)}"`} (w:id ${id})`,
        rank: 1,
      },
    ];
  });
}

/** What the change put into the file twice. */
export function putTwice(was: OpenDocument, now: OpenDocument): Finding[] {
  const [old, own] = [wordRead(was), wordRead(now)];
  return [linesTwice, linesFar, rowsTwice, commentsTwice, commentsCopied].flatMap((find) => find(old, own));
}
