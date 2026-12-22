// A new line of a page's file, put on the page as its own print: its words, "# " before a heading's, and in braces
// before them what it says of its place and look, `{40% down, 12% across, 14 pt, red, "Songti SC"} text`; what it
// does not say it takes from the line before it. And in the folder's words what a save made of it.
import type { NewAnswer, NewLine, NewRefusal, Ran, Said } from "../../core/pdf/print/index.ts";

/** The forms a line's braces take, as a refusal shows them. */
const FORMS = "write a new line as `{N% down, N% across, N pt, bold, red, \"Font name\"} text`, with only those it needs, or `centred` or `right` for its side";

const COLOURS: Readonly<Record<string, string>> = {
  black: "#000000",
  white: "#ffffff",
  grey: "#666666",
  gray: "#666666",
  red: "#c00000",
  blue: "#1f4e9e",
  green: "#1e7b34",
  orange: "#c55a11",
  yellow: "#ffc000",
  purple: "#7030a0",
};
const NOTHING: Said = { down: null, across: null, side: null, size: null, colour: null, bold: null, italic: null, font: null };

function part(text: string): Partial<Said> | null {
  const t = text.trim();
  const share = /^(\d+(?:\.\d+)?)\s*% (down|across)$/iu.exec(t);
  if (share !== null) {
    const n = Number(share[1]);
    return n > 100 ? null : share[2]?.toLowerCase() === "down" ? { down: n } : { across: n };
  }
  const size = /^(\d+(?:\.\d+)?)\s*pt$/iu.exec(t);
  if (size !== null) return Number(size[1]) >= 4 && Number(size[1]) <= 200 ? { size: Number(size[1]) } : null;
  const font = /^["“](.+)["”]$/u.exec(t);
  if (font !== null) return { font: font[1] ?? null };
  if (/^#[0-9a-f]{6}$/iu.test(t)) return { colour: t.toLowerCase() };
  const word = t.toLowerCase();
  if (word in COLOURS) return { colour: COLOURS[word] ?? null };
  if (/^cent(?:red|re|er|ered)$/u.test(word)) return { side: "centre" };
  if (word === "left" || word === "right") return { side: word };
  if (word === "bold") return { bold: true };
  if (word === "italic") return { italic: true };
  return word === "regular" ? { bold: false, italic: false } : null;
}

/** A contents entry: its title, " | " or the dots a printed one shows, and its page number, in figures or as "iv". */
const ENTRY = /^(.*?\S)\s*(?: \| |(?:\.\s*){3,}|(?:…\s*)+)\s*(\d{1,3}|[ivx]+)$/u;

/** A line in this folder's form: "[Heading 2] words", as a Word file's folder has it, as "## words", and its braces first. */
const formed = (line: string): string =>
  line
    .trim()
    .replace(/^(\{[^}]*\}\s*)?\[(?:(title|heading 1)|subtitle|heading \d)\]\s*/iu, (_, braces: string | undefined, first: string | undefined) => `${braces ?? ""}${first === undefined ? "##" : "#"} `)
    .replace(/^(#+)\s+(\{[^}]*\})\s*/u, "$2 $1 ");

/** A new line read: its words with what it says of itself, or why it is none. */
export function newLineOf(line: string): Pick<NewLine, "text" | "number" | "heading" | "said" | "cells"> | { readonly unread: string } {
  const all = formed(line);
  const braces = /^\{([^}]*)\}\s*(.*)$/u.exec(all);
  const rest = braces?.[2] ?? all;
  const heading = /^#+\s+/u.exec(rest);
  let said = NOTHING;
  for (const p of (braces?.[1] ?? "").split(/,(?=(?:[^"“”]*["“][^"“”]*["”])*[^"“”]*$)/u).filter((x) => x.trim() !== "")) {
    const one = part(p);
    if (one === null) return { unread: `"${p.trim()}" in its braces is nothing ao reads: ${FORMS}` };
    said = { ...said, ...one };
  }
  const words = heading === null ? rest : rest.slice(heading[0].length);
  const entry = ENTRY.exec(words);
  const text = entry?.[1] ?? words;
  if (text === "") return { unread: `it has no words: ${FORMS}` };
  const cells = words.includes(" | ") ? words.split(" | ").map((c) => c.trim()) : null;
  const level = heading === null ? 0 : heading[0].startsWith("##") ? 2 : 1;
  // A row of more cells than two is a table's, whose last figure is no page's number.
  if (cells !== null && cells.length > 2) return { text: words, number: null, heading: level, said, cells };
  return { text, number: entry?.[2] ?? null, heading: level, said, cells };
}

const quoted = (list: readonly string[]): string => list.map((c) => `"${c}"`).join(", ");
const short = (s: string): string => (s.length <= 60 ? s : `${s.slice(0, 59).trimEnd()}…`);

/** A new line's words as they are written in the page's file. */
export const wordsOf = (l: NewLine): string => `${short(l.text)}${l.number === null ? "" : ` | ${l.number}`}`;

/** Why a new line was not printed, and what to write. */
export function newWhy(r: NewRefusal, l: NewLine): string {
  switch (r.why) {
    case "letters":
      return `no font of the file or of this machine holds ${quoted(r.missing.slice(0, 12))}${r.missing.length > 12 ? " and more" : ""}: name one that does (\`{"Font name"} ${wordsOf(l)}\`), once it is installed here or stands as a .ttf, .otf or .ttc beside the PDF`;
    case "shaped":
      return `${quoted(r.missing.slice(0, 8))} ${r.missing.length === 1 ? "is a letter that joins or turns with those beside it" : "are letters that join or turn with those beside them"}, which ao does not set on a page: tell the user, or make the page in Word and bring it in with page-order.md`;
    case "where":
      return `the page is a scan, and ao cannot tell its free places from its words: look at the page, and say where the line goes (\`{N% down, N% across} ${wordsOf(l)}\`)`;
    case "cells":
      return `the page has no row of ${l.cells?.length ?? 1} cells beside it that it could be set like: write each cell as a line of its own at its place, \`{N% down, N% across} ${short(l.cells?.[0] ?? l.text)}\``;
    case "there":
      return r.says === null
        ? `the page has that line with no number, and no entry with one beside it: write the number at its place, \`{N% down, N% across} ${l.number ?? ""}\``
        : `the page has that entry already, with ${r.says}: change the number in its line`;
    case "wide":
      return `a word of it is wider than the page's text at ${r.size} pt: write it smaller (\`{${Math.max(4, Math.floor(r.size * 0.7))} pt} ${wordsOf(l)}\`)`;
    case "taken": {
      if (r.on === "foot") return `the page is full: it would stand under the foot of the file's text, ${r.down}% down. Write it on a page of its own (\`new page\` in page-order.md), or the lines over it shorter`;
      const on = r.on === "edge" ? "it would run off the paper" : r.on === "drawing" ? "it would stand on a line or a picture" : `it would stand on "${short(r.on.words)}"`;
      const free = r.free === null ? "and the page has no free place of its size: write it shorter or smaller, or on a page of its own (`new page` in page-order.md)" : `and the page is free for it at ${r.free}% down: write \`{${r.free}% down} ${wordsOf(l)}\``;
      const room = r.lines === null ? "" : `, and what is under it can go down by ${r.lines === 0 ? "no line" : r.lines === 1 ? "1 line" : `${r.lines} lines`} before it meets the foot of the text or what must stay`;
      return `${on} there (${r.down}% down)${room}, ${free}`;
    }
  }
}

/** What became of a new line that runs in the margins of the file's other pages. */
export const newRuns = ({ line, runs }: Ran): string =>
  runs.there
    ? `"${wordsOf(line)}" is on the page already, among the lines that run on every page, as "${short(runs.text)}", so it is not printed twice`
    : `"${wordsOf(line)}" is printed at the ${runs.row === "top" ? "head" : "foot"} of the page, where the other pages have it, in their look`;

/** What became of an entry the page has already. */
function thereNow(a: Extract<NewAnswer, { readonly rows: unknown }>): string {
  const [number, link, mark] = [a.lacks?.length !== 0, a.goes?.link === true, a.goes?.bookmark === true];
  const got = [...(number ? ["its number"] : []), ...(link ? ["its link"] : []), ...(mark ? ["its bookmark"] : [])];
  const now = got.length === 0 ? "" : `, and has ${[got.slice(0, -1).join(", "), got.at(-1) ?? ""].filter((x) => x !== "").join(" and ")} now, like those beside it`;
  return `"${wordsOf(a.line)}" is on the page already, so it is not printed twice${now}`;
}
/** Whether the page has a new line as it had it, with nothing put in. */
export const asItWas = (a: Extract<NewAnswer, { readonly rows: unknown }>): boolean =>
  a.lacks?.length === 0 && a.goes?.link !== true && a.goes?.bookmark !== true;

/** What the page prints now of a new line. */
export function newNow(a: Extract<NewAnswer, { readonly rows: unknown }>): string {
  const rows = a.rows.length === 1 ? "" : ` on ${a.rows.length} lines`;
  const instead = a.instead.map((x) => `, as ${x.wanted} is not at hand with these letters`);
  const under = a.by === 0 ? "" : `, and what stands under it is ${Math.round(a.by)} pt lower`;
  if (a.lacks !== null) return thereNow(a);
  const has = [...(a.goes?.link === true ? ["a link"] : []), ...(a.goes?.bookmark === true ? ["a bookmark"] : [])];
  const goes = has.length === 0 ? "" : `, with ${has.join(" and ")} to its page`;
  const other = a.goes?.page == null ? "" : `. Its page is ${a.goes.page}, as the other entries count, so write that number there`;
  return `"${wordsOf(a.line)}" is printed${rows} ${a.down}% down the page, ${Math.round(10 * a.size) / 10} pt, in ${a.fonts.join(" and ")}${instead[0] ?? ""}${goes}${under}${other}`;
}
