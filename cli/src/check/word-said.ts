// What is said of a Word file's pages in words for a file whatever wrote it: a save's notes name the lines of its folder
// and the words those lines take, which a file changed by a script has none of.
import type { Finding } from "@agentic-office/service/ao/check";
import type { BodyLine } from "../page-lines.ts";
import type { Laid, PageNote } from "../page-note.ts";

/** Words of a line that name it. */
const QUOTED = 6;

/** A line's first words by its anchor, a table's those of its first row. */
function wordsAt(lines: readonly BodyLine[], anchor: string): string {
  const at = lines.findIndex((l) => l.anchor === anchor || l.row?.table === anchor);
  const own = lines.slice(Math.max(0, at)).find((l) => (l.anchor === anchor || l.row?.table === anchor) && l.draws.words.length > 0);
  const words = at < 0 || own === undefined ? [] : own.draws.words;
  return `"${words.slice(0, QUOTED).join(" ")}${words.length > QUOTED ? " …" : ""}"`;
}

const plain = (text: string, lines: readonly BodyLine[]): string =>
  text
    .replace(/, \{[0-9a-z]{6}\}(?= "|(?= ")|,|$)/gu, "")
    .replace(/\{[0-9a-z]{6}\} (?=")/gu, "")
    .replace(/\{([0-9a-z]{6})\}/gu, (_, a: string) => wordsAt(lines, a));

/** The kind of a note, its key less the line it is of. */
const kindOf = (n: PageNote): string => n.key.replace(/ (?:before )?\{.*$/u, "").replace(/ \d+$/u, "");

/** What puts each kind right, as Word and its file name it. */
const FIXES: readonly (readonly [RegExp, string])[] = [
  [/^heading/u, 'Set "keep with next" (w:keepNext) on the heading'],
  // Rows kept whole can go over the page and leave the table's first one at its foot.
  [/^row/u, "Keep each row of the table on one page (w:cantSplit), and its first row with the one under it (w:keepNext in its paragraphs)"],
  [/^table split/u, 'Set "keep with next" (w:keepNext) on the paragraphs of its rows, but not the last row\'s'],
  [/^no header row/u, "Repeat its first row at the top of each page (w:tblHeader)"],
  [/^table start/u, "Repeat its first row at the top of each page (w:tblHeader), and keep it with the row under it (w:keepNext)"],
  [/^last row/u, 'Set "keep with next" (w:keepNext) on the paragraphs of the row before it, so that two go over, or make room for it on the page before'],
  [/^alone/u, 'Set "keep with next" (w:keepNext) on the paragraph before, so that it goes along, or gain the room on the page before from empty lines and the space between paragraphs'],
  [/^second page/u, "If it should stay one page, gain the room from empty lines, the space between paragraphs or the margins"],
  [/^signing/u, 'Set "keep with next" (w:keepNext) on the lines before them, so that the text they sign goes along'],
];

const upper = (t: string): string => t.charAt(0).toUpperCase() + t.slice(1);

function fixOf(n: PageNote): string {
  const known = FIXES.find(([is]) => is.test(n.key))?.[1];
  if (known !== undefined) return /, without the empty /u.test(n.fix) || n.fix.startsWith("Without the empty") ? `${known}, and take out the empty lines under it` : known;
  // The first way it gives needs no line of a folder.
  return upper(n.fix.split(/ \(|; or |, or /u)[0] ?? n.fix);
}

/** The same for the same words in another reading of the file, whose lines have other anchors. */
export const sameNote = (n: PageNote, { lines }: Laid): string =>
  `${kindOf(n)} ${/\{([0-9a-z]{6})\}/u.exec(n.key)?.[1]?.replace(/^.*$/u, (a) => wordsAt(lines, a)) ?? ""}`;

/** Kinds that leave a page a person would call broken; the others are a page's end that could be better. */
const BROKEN = /^(?:foot|empty page)/u;

export const pageSaid = (n: PageNote, laid: Laid): Finding => ({
  key: `page ${sameNote(n, laid)}`,
  at: `${n.at}, as LibreOffice ends the pages`,
  seen: plain(n.seen, laid.lines).replace(/ by this session's (?:changes|lines? .*)$/u, " by what stands before it now"),
  fix: fixOf(n),
  rank: BROKEN.test(n.key) ? 1 : 2,
});

/** Pages between others with nothing on them but what each page repeats, which no line of the text asks for twice. */
export function emptyPages({ pages, lines, placing }: Laid): PageNote[] {
  const drawn = placing.of.map((of) => of.filter((at) => at >= 0));
  return pages.flatMap((p, i): PageNote[] => {
    if (i === 0 || (placing.body[i] ?? []).includes(true)) return [];
    const [last, next] = [Math.max(-1, ...drawn.slice(0, i).flat()), Math.min(lines.length, ...(drawn[i + 1] ?? []))];
    const then = lines[next];
    if (last < 0 || then === undefined || next <= last) return [];
    const between = lines.slice(last + 1, next);
    if (between.some((l) => l.draws.object === true) || then.draws.object === true) return [];
    const blank = between.some((l) => l.breaks !== true && l.draws.words.length === 0);
    const fix = blank ? "Take out the empty lines before it" : "Take out one of the page breaks before it";
    return [{ key: `empty page before {${then.anchor}}`, page: p.page, at: `page ${p.page}`, seen: "it is empty", fix }];
  });
}
