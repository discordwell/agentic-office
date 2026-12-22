// Pages whose number or footer is typed in the body, a line above a page break, as a file made from a PDF holds them:
// lines a session adds to such a page push its end over the foot, and the typed number then stands on a page of its
// own, alone or under the text's last lines. ao look and a save's receipt name each such page, with the session's
// lines that did it and what puts the number back. A page that was so when the session began is the document's own.
import { readFileSync } from "node:fs";
import { plural } from "@agentic-office/contracts/view";
import { wordGiven } from "@agentic-office/service/ao";
import type { Paths } from "@agentic-office/host/state";
import { laidPages, type LaidPages } from "./laid-pages.ts";
import type { Limit } from "./limit.ts";
import { LIBRE } from "./page-drawer.ts";
import { linesDown } from "./lines-down.ts";
import {
  bodyCountsOf,
  bodyFlags,
  bodyLinesOf,
  folderLines,
  norm,
  pageSpans,
  shape,
  type BodyLine,
  type PageText,
} from "./page-lines.ts";

/** The words of a break at the end of a line that holds others. */
const BREAK = / (?:page break|section break\b.*)$/u;
/** A page number alone, in the words norm leaves: "2", "page 2", "page 2 of 21", "2 21", "iv". */
const NUMBER =
  /^(?:p(?:age|g)? )?(?:\d{1,4}|(?=[ivx])x{0,4}(?:ix|iv|v?i{0,3}))(?:(?: of)? \d{1,4})?(?: page)?$/u;
/** At most this many drawn lines, a typed number's among them, are the end of the page before, pushed over. */
const TAIL = 5;
/** At most this many of the session's lines are named on a page, and this many pages; the rest are counted. */
const NAMED = 3;
const PAGES = 5;

/** A typed page number or footer line: its line in the folder, its words, and which of the two it is. */
interface Foot {
  readonly at: number;
  readonly words: string;
  readonly number: boolean;
}

/** Each line that ends a page, before a break or the document's end, or above the number that does. */
function endings(lines: readonly BodyLine[]): Foot[] {
  const out: Foot[] = [];
  let ends = true;
  for (let at = lines.length - 1; at >= 0; at--) {
    const l = lines[at];
    if (l === undefined || (l.words === "" && l.row === undefined)) continue;
    const words = l.words.replace(BREAK, "");
    const text = l.breaks !== true && l.row === undefined && l.table === undefined;
    const last: boolean = ends || words !== l.words;
    const number: boolean = text && last && NUMBER.test(words);
    if (text && last && l.heading === undefined && l.item !== true) out.unshift({ at, words, number });
    ends = l.breaks === true || l.pageBreak === true || number;
  }
  return out;
}

/**
 * The typed page numbers, and the footer lines: those that end two pages at least with the same words but numbers. A
 * line whose words stand as often where no page ends is one of a list, "Plum jam, 2 lids, tray 15".
 */
export function typedFeet(lines: readonly BodyLine[]): Foot[] {
  const all = endings(lines);
  const count = new Map<string, number>();
  for (const f of all) count.set(shape(f.words), (count.get(shape(f.words)) ?? 0) + 1);
  const inside = new Map<string, number>();
  const ends = new Set(all.map((f) => f.at));
  for (const [at, l] of lines.entries())
    if (!ends.has(at) && l.words !== "") inside.set(shape(l.words), (inside.get(shape(l.words)) ?? 0) + 1);
  return all.filter((f) => {
    const n = count.get(shape(f.words)) ?? 0;
    return f.number || (n > 1 && (inside.get(shape(f.words)) ?? 0) < n);
  });
}

/** A page that ends with a typed foot after a few lines: its number, how many, the last one's words and the foot. */
interface Pushed {
  readonly page: number;
  readonly count: number;
  readonly last: string;
  readonly foot: Foot;
  /** Whether each of its lines is a typed foot. */
  readonly alone: boolean;
}

function shortFeet(pages: readonly PageText[], lines: readonly BodyLine[]): Pushed[] {
  const feet = typedFeet(lines);
  if (feet.length === 0) return [];
  const body = bodyLinesOf(pages);
  const counts = bodyCountsOf(pages);
  const spans = pageSpans(body, lines);
  return pages.flatMap(({ page }, i) => {
    const drawn = body[i] ?? [];
    const count = counts[i] ?? 0;
    const last = drawn.at(-1) ?? "";
    if (i === 0 || pages[i - 1]?.page !== page - 1 || count > TAIL) return [];
    const from = spans[i - 1]?.first ?? 0;
    const foot = feet.find((f) => f.at >= from && f.words === norm(last));
    const alone = drawn.every((l) => feet.some((f) => f.words === norm(l)));
    return foot === undefined ? [] : [{ page, count, last, foot, alone }];
  });
}

/**
 * Whether the page that held the foot when the session began held more lines over it than now; null where no page
 * held it. A number can be a line of its own elsewhere, in a table: only a page's last lines are read.
 */
function heldMore(was: readonly PageText[], p: Pushed): boolean | null {
  const flags = bodyFlags(was);
  const over = was.flatMap((g, i) => {
    const isFoot = g.lines.map((l) => norm(l) === p.foot.words);
    const body = g.lines.map((_, k) => flags[i]?.[k] === true && isFoot[k] !== true);
    return isFoot.slice(-3).includes(true) ? [linesDown(g, body)] : [];
  });
  return over.length === 0 ? null : Math.min(...over) > p.count - 1;
}

/** The first line of the page whose typed foot this is: the one after the break before it. */
function pageStart(lines: readonly BodyLine[], foot: Foot): number {
  for (let k = foot.at - 1; k >= 0; k--) {
    const l = lines[k];
    if (l?.pageBreak === true) return k;
    if (l?.breaks === true || BREAK.test(l?.words ?? "")) return k + 1;
  }
  return 0;
}

/** What puts the foot back: the session's lines cut or shortened, an empty line taken out, or space taken off. */
function moves(p: Pushed, own: readonly BodyLine[], mine: readonly string[]): string {
  const empty = own.findLast((l) => l.words === "" && l.row === undefined && l.breaks !== true);
  // A style's space is the whole document's: only a line's own is this page's to take off.
  const spaced = own
    .map((l) => ({ l, own: /^its line's own (\[.*\b[1-9][\d.]* pt .*\])$/u.exec(l.spacing ?? "")?.[1] }))
    .find((x) => x.own !== undefined);
  const most = plural(p.count, "line");
  const ways = [
    mine.length === 0
      ? `make the text of page ${p.page - 1} ${most} shorter`
      : `cut or shorten ${mine.length === 1 ? "it" : "them"} so that page ${p.page - 1} holds ${most} less`,
    ...(empty === undefined ? [] : [`take out the empty line {${empty.anchor}} there`]),
    ...(spaced === undefined
      ? []
      : [`take space off lines there that have their own, as {${spaced.l.anchor}} has ${spaced.own}`]),
  ];
  return ways.join(", or ");
}

/** What is said of a page; `isMine`: whether a line of the folder holds words the session wrote. */
function noteOf(
  p: Pushed,
  lines: readonly BodyLine[],
  isMine: (words: string) => boolean,
): FootNote {
  const own = lines.slice(pageStart(lines, p.foot), p.foot.at);
  const mine = [...new Set(own.filter((l) => isMine(l.words)).map((l) => l.anchor))];
  const kind = p.foot.number ? "typed page number" : "typed footer line";
  const foot = `the ${kind} "${p.last}", {${lines[p.foot.at]?.anchor ?? ""}}`;
  const before = `page ${p.page - 1}`;
  const rest = p.count - 1;
  const holds = p.alone
    ? foot
    : `the last ${rest === 1 ? "line" : `${rest} lines`} of ${before}'s text and ${foot}`;
  const names = mine.slice(0, NAMED).map((a) => `{${a}}`);
  const more = mine.length > NAMED ? ` and ${mine.length - NAMED} more` : "";
  const by =
    mine.length === 0
      ? "changes"
      : `${mine.length === 1 ? "line" : "lines"} ${names.join(", ")}${more}`;
  return {
    page: p.page,
    seen: `holds only ${holds}, pushed off ${before} by this session's ${by}`,
    fix: moves(p, own, mine),
  };
}

/** A page a session's lines left with a typed number or footer: what it shows, "holds only …", and what puts it right. */
export interface FootNote {
  readonly page: number;
  readonly seen: string;
  readonly fix: string;
}

/** The notes as lines, each page's after `before` and its number, `page 3: it holds only …`. */
export function footLines(notes: readonly FootNote[], before = "", after = ": it"): string[] {
  const more = notes.length - PAGES;
  return [
    ...notes.slice(0, PAGES).map((n) => `${before}page ${n.page}${after} ${n.seen}: ${n.fix}.`),
    ...(more > 0
      ? [`${plural(more, "more page")} ${more === 1 ? "ends" : "end"} so, with a typed page number or footer pushed over.`]
      : []),
  ];
}

/**
 * Each page of the file on disk, laid out as `laid`, that this session's lines left with a typed page number or footer
 * line and at most a few lines over it. None before the session's first save, or where the file as the session first
 * read it (`seed`) cannot be laid out to say what its pages held.
 */
export async function pushedFeet(
  p: Paths,
  seed: Uint8Array | null,
  laid: LaidPages,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<FootNote[]> {
  const lines = folderLines(p.folder);
  const found = shortFeet(laid.pages, lines);
  const now = new Uint8Array(readFileSync(p.file));
  if (found.length === 0 || seed === null || Buffer.from(seed).equals(now)) return [];
  const was = await laidPages(p, seed, env, limit, laid.by === LIBRE);
  if (was?.by !== laid.by) return [];
  const had = new Set(wordGiven(seed, null).map(norm));
  const fresh = wordGiven(now, null)
    .map(norm)
    .filter((w) => !had.has(w));
  // A long paragraph goes on over several lines of the folder.
  const isMine = (words: string): boolean =>
    words !== "" && !had.has(words) && fresh.some((w) => w.includes(words));
  return found
    .filter((x) => heldMore(was.pages, x) ?? x.alone)
    .map((x) => noteOf(x, lines, isMine));
}

/**
 * The same pages of the file a save wrote, laid out only where the folder holds a typed page
 * number or footer line: a layout costs every save it runs on.
 */
export async function savedFeet(
  p: Paths,
  seed: Uint8Array | null,
  env: NodeJS.ProcessEnv,
  limit: Limit,
): Promise<{ readonly by: string; readonly notes: readonly FootNote[] }> {
  const none = { by: LIBRE, notes: [] };
  if (seed === null || typedFeet(folderLines(p.folder)).length === 0) return none;
  const laid = await laidPages(p, new Uint8Array(readFileSync(p.file)), env, limit);
  return laid === null ? none : { by: laid.by, notes: await pushedFeet(p, seed, laid, env, limit) };
}
