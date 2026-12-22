// A new note's line that is in no form a save reads, and is one change from one: what it lacks and the line to write.
import { NOTE_INKS } from "@agentic-office/types";
import { newNote } from "./new-note.ts";

/** One thing a line lacks, and the line with it put right. */
interface Miss {
  readonly why: string;
  readonly now: string;
}

const KIND = "printed note|printed|highlight|underline|icon|note";
const INKED = new RegExp(String.raw`^((?:${KIND})\b.*?|[^":]*?) in ((?:light |dark |bright )?[a-z]+)(?=(?: on| page| after| level| "|,|:|$))`, "u");
/** A line's kind and ink. */
const START = new RegExp(String.raw`^(?:${KIND})\b(?: in (?:${NOTE_INKS.join("|")}))?(?=[ ,:])`, "u");
const inkList = `${NOTE_INKS.slice(0, -1).join(", ")} or ${NOTE_INKS.at(-1) ?? ""}`;

/** The line up to its first quoted words or its colon, where its kind, ink and page stand. */
const headIn = (line: string): string => /^[^":]*/u.exec(line)?.[0] ?? "";

function noText(line: string): Miss | null {
  return /:\s*\S/u.test(line.replace(/"[^"]*"/gu, '""'))
    ? null
    : { why: "a note's own words come after a colon", now: `${line.replace(/[\s:]+$/u, "")}: what to say` };
}

function otherInk(line: string): Miss | null {
  const m = INKED.exec(line);
  const ink = m?.[2] ?? "";
  if (m === null || (NOTE_INKS as readonly string[]).includes(ink)) return null;
  return { why: `an ink is ${inkList}, and ${ink} is none`, now: `${m[1] ?? ""}${line.slice(m[0].length)}` };
}

function noPage(line: string): Miss | null {
  if (/\bpage \d|\{/u.test(headIn(line))) return null;
  const start = START.exec(line)?.[0] ?? "";
  const rest = line.slice(start.length).trim().replace(/^on (?=")/u, "");
  return { why: "it names no page", now: `${start}${start === "" ? "" : " "}on page 1${/^[:,]/u.test(rest) ? "" : " "}${rest}` };
}

/** `highlight in red on page 1: text`: the kind, what follows it, and the text. */
const WORDLESS = /^(highlight|underline)( in [a-z]+)? (on (?:page \d+|\{?[0-9a-z]{6}\}?)(?:, \d+% down)?):\s*(.+)$/u;

function noWords(line: string): string | null {
  const m = WORDLESS.exec(line);
  if (m === null) return null;
  const [, kind = "", ink = "", at = "", text = ""] = m;
  const icon = `icon${ink} ${at}: ${short(text)}`;
  const a = `${kind === "highlight" ? "a" : "an"} ${kind}`;
  if (!at.includes("page")) return `${a} marks words of a page, and a field or a box has none: write \`${icon}\``;
  const quoted = `${kind}${ink} ${at.replace(/,.*$/u, "")} "the words to mark": ${short(text)}`;
  return `${a} marks words, and it quotes none: write \`${quoted}\`, or \`${icon}\` for a note that marks no words`;
}

const short = (s: string): string => (s.length <= 40 ? s : `${s.slice(0, 39).trimEnd()}…`);

/** Why `line` is no new note, with what to write in its place; null where it is no single change from one. */
export function noteMiss(line: string): string | null {
  let now = line;
  const whys: string[] = [];
  for (const find of [noText, otherInk, noPage]) {
    const miss = find(now);
    if (miss === null) continue;
    whys.push(miss.why);
    now = miss.now;
  }
  const marks = noWords(now);
  if (marks !== null) return [...whys, marks].join("; ");
  const item = whys.length === 0 ? null : newNote(now);
  if (item === null) return null;
  const text = "note" in item ? (item.note ?? "") : "";
  return `${whys.join(", and ")}: write \`${now.slice(0, now.length - text.length)}${short(text)}\``;
}
