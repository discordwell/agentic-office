// A piece's facts typed where its words go: after its line's colon (`content: · text 18 pt`), or alone on a line of
// their own between the piece's line and its first paragraph, a table's anywhere under its line. A folder shows them on
// the piece's line and nowhere else, so they are read there, before anything else reads the file, and the receipt says
// so; a line's own facts are read once each and after its box (line-facts.ts). Only a whole fact in the form a folder
// shows is one: a paragraph that merely starts like one, `text 18 pt is too small`, is words. A figure typed on a new
// slide number's line, `slide number: 9`, is no words either: the number is a field that counts itself.
import { allPieces, colourOf, parseSlide, pieceHeadOf, wordsAt } from "@agentic-office/service/ao/deck";
import { presetNamed } from "@agentic-office/service/core/pieces";
import type { Noted } from "./change.ts";
import { fillIn, fillNamed, INK, WORDS_ON } from "./diff-colours.ts";
import { knownOf, type DeckBase } from "./folder.ts";
import { clausesOf, forCells, isTablesOwn, tidied, uncoloned, withEach } from "./line-facts.ts";
import { PARA_KEYS, PARA_LOOKS } from "./para-looks.ts";
import { factsApart, runsSaid, type Run } from "./facts-apart.ts";

const N = String.raw`\d+(?:\.\d+)?`;
const FACE = String.raw`[A-Z]\w*(?: [A-Z]\w*){0,3}(?: \(drawn here with [^()]+\))?`;
const SIZE = new RegExp(`^text ${N}(?: ?[–-] ?${N})? pt$`, "u");
const SHOWN: readonly RegExp[] = [
  new RegExp(`^fits(?:, ${N} in free)?$`, "u"),
  new RegExp(`^inset(?:(?: [ltrb] ${N})+| 0) in$`, "u"),
  new RegExp(`^(?:(?:Latin|East Asian|complex script) )?fonts? ${FACE}(?:, ${FACE})*$`, "u"),
  new RegExp(`^letter spacing -?${N}(?:, -?${N})* pt$`, "u"),
  /^autofit off$/u,
  /^anchored (?:top|middle|bottom)$/u,
];

const isColours = (s: string): boolean => {
  const [ink, fill] = [INK.exec(s)?.[1], fillNamed([s])];
  if (ink !== undefined || fill !== undefined) return fill === "none" || colourOf(ink ?? fill ?? "") !== null;
  const m = WORDS_ON.exec(s);
  const on = fillIn(m?.[2] ?? "")?.split(",")[0];
  return m !== null && colourOf(m[1] ?? "") !== null && (on === undefined || colourOf(on) !== null);
};

/** A word that aligns, which alone after a colon may be the piece's words. */
const isSide = (s: string): boolean => PARA_LOOKS.align.is.test(s);
const isPara = (s: string): boolean => PARA_KEYS.some((k) => PARA_LOOKS[k].is.test(s) && PARA_LOOKS[k].value(s) !== null);

/** A whole fact of a text piece, in the form its line shows it. */
const isFact = (s: string): boolean => SIZE.test(s) || isColours(s) || isPara(s) || SHOWN.some((r) => r.test(s));

/** A fact a table's line takes, among those typed after the word `table` or on a line of their own under its rows. */
const isTableFact = (s: string): boolean => isFact(s) || isTablesOwn(s);

/** The facts that start what a line holds after its colon, and the words after them; null where it starts with none. */
function ledBy(tail: string): { readonly facts: readonly string[]; readonly words: string } | null {
  const dot = /^\s*·\s+/u.exec(tail)?.[0] ?? "";
  const rest = tail.slice(dot.length).trimEnd();
  const table = /^table · (.+)$/u.exec(rest);
  if (table !== null) {
    const facts = clausesOf(table[1] ?? "");
    return facts.every(isTableFact) ? { facts, words: "table" } : null;
  }
  // The facts end at a colon of their own, or with the line.
  for (let at = rest.indexOf(": "); at >= 0; at = rest.indexOf(": ", at + 1)) {
    const facts = clausesOf(rest.slice(0, at));
    if (facts.every(isFact)) return { facts, words: rest.slice(at + 2) };
  }
  const all = clausesOf(rest.replace(/:$/u, ""));
  if (all.every(isFact) && (dot !== "" || !all.every(isSide))) return { facts: all, words: "" };
  const n = all.findIndex((x) => !isFact(x));
  return dot !== "" && n > 0 ? { facts: all.slice(0, n), words: clausesOf(rest).slice(n).join(" · ") } : null;
}

/** A piece's line with `facts` on it, each in place of the line's own of its kind, and `words` after its colon. */
function withFacts(line: string, facts: readonly string[], words: string): string {
  const at = wordsAt(line);
  const own = (at < 0 ? line.replace(/\s*:?\s*$/u, "") : line.slice(0, at)).split(" · ");
  const head = withEach(own, facts, own).join(" · ");
  const anchored = /^\s*\{/u.test(line);
  return words !== "" ? `${head}: ${words}` : anchored ? head : `${head}:`;
}

/** What names the piece in the receipt: its anchor, else its line's first words. */
const nameOf = (line: string): string => {
  const h = pieceHeadOf(line.trimStart());
  return h.anchor === null ? h.label : `{${h.anchor}} ${h.label.split(" · ")[0] ?? ""}`;
};

const said = (facts: readonly string[], piece: string): string => {
  const list = facts.map((f) => `\`${f}\``).join(" and ");
  return facts.length === 1 && SIZE.test(facts[0] ?? "")
    ? `${list} is read as the text size of ${piece}, not as words on the slide`
    : `${list} ${facts.length === 1 ? "is read as a fact" : "are read as facts"} of ${piece}, not as words on the slide`;
};

/** What a piece's line holds after its colon, as written; "" with none. */
const tailOf = (line: string): string => (wordsAt(line) < 0 ? "" : line.slice(wordsAt(line) + 2));

/** A piece's line as the folder showed it, "" for a new piece's, and whether the piece is a table or a picture. */
interface Shown {
  readonly line: string;
  readonly table: boolean;
  readonly picture: boolean;
}

/** The lines of a file that hold a text piece, a picture or a table, by index. */
function pieceLines(base: DeckBase, file: string, text: string): Map<number, Shown> {
  const known = knownOf(base);
  const shown = (base.files[file] ?? "").split("\n");
  const was = parseSlide(base.files[file] ?? "", known, base.layouts);
  const had = new Map(allPieces(was.pieces).map((p) => [p.anchor, { line: shown[p.line - 1] ?? "", table: p.rows.length > 0 }] as const));
  const places = new Set(Object.values(base.layouts).flat());
  const out = new Map<number, Shown>();
  for (const p of allPieces(parseSlide(text, known, base.layouts).pieces)) {
    const name = p.label.split(" · ")[0] ?? "";
    const forms = /^(?:chart|pieces|drawing)\b/u.test(name) || /^(?:chart|pieces|picture|drawing)\b/u.test(p.text ?? "");
    if (forms || p.chart !== null || p.members.length > 0) continue;
    if (p.anchor === null && !["text box", "table", "picture"].includes(p.kind ?? "") && !places.has(name) && presetNamed(name) === null) continue;
    const mine = p.anchor === null ? undefined : had.get(p.anchor);
    out.set(p.line - 1, {
      line: mine?.line ?? "",
      table: mine?.table === true || p.kind === "table" || p.rows.length > 0,
      picture: /^picture\b/u.test(name),
    });
  }
  return out;
}

/** The facts a line under a piece holds alone, or null: under a picture, whose words go on no line, its link. */
function alone(line: string, { table, picture }: Shown): readonly string[] | null {
  const link = picture ? /^(?:· )?link:? (\S+)$/u.exec(line.trim())?.[1] : undefined;
  if (link !== undefined) return [`link ${link}`];
  const facts = clausesOf((table ? uncoloned(line.trim()) : line.trim()).replace(/^·\s+/u, ""));
  return facts.every(table ? isTableFact : isFact) && !facts.every(isSide) ? facts : null;
}

/**
 * The lines of facts alone under the piece at `k`, by index: before its first paragraph, and for a table anywhere
 * under its line, before the next piece's or the notes'.
 */
function factsUnder(lines: readonly string[], k: number, was: Shown, pieces: ReadonlyMap<number, Shown>): Map<number, readonly string[]> {
  const out = new Map<number, readonly string[]>();
  for (let i = k + 1; i < lines.length && !pieces.has(i); i++) {
    const s = lines[i] ?? "";
    if (s.trim() === "" || s.trim().startsWith("⚑")) continue;
    const facts = alone(s, was);
    if (facts !== null) out.set(i, facts);
    else if (!was.table || !/^\s/u.test(s)) break;
  }
  return out;
}

/** The lines of new slide numbers with a figure typed after the colon, by index. */
const figured = (base: DeckBase, text: string): number[] =>
  parseSlide(text, knownOf(base), base.layouts)
    .pieces.filter((p) => p.anchor === null && p.label === "slide number" && /^\d{1,4}$/u.test(p.text ?? ""))
    .map((p) => p.line - 1);

/** The language a folder shows on a line whose words are marked in another than the deck's, no look of the piece. */
const LANGUAGE = / · (languages? [a-z]{2,3}(?:-[A-Za-z]{2,4})?)(?= · |: |:?\s*$)/u;

/** A new piece's line without the language of the line it was copied from, which `noted` says once a file. */
function noLanguage(line: string, at: Noted["at"], noted: Noted[]): string {
  const said = LANGUAGE.exec(line)?.[1];
  if (said === undefined) return line;
  const why = "is left off a new piece's line: its words are marked in the deck's language, which deck.md's `language:` line sets";
  if (!noted.some((n) => n.note.endsWith(why))) noted.push({ at, note: `\`${said}\` ${why}` });
  return line.replace(LANGUAGE, "");
}

/** One slide's file with such facts on their pieces' lines, and what was read so. */
function onLines(base: DeckBase, file: string, text: string, runs: Run[]): { readonly text: string; readonly noted: Noted[] } {
  const lines = text.split("\n");
  const noted: Noted[] = [];
  for (const k of figured(base, text)) {
    const typed = (lines[k] ?? "").trim();
    lines[k] = (lines[k] ?? "").replace(/\s*:\s*\d+\s*$/u, "");
    noted.push({ at: { file, line: k + 1 }, note: `\`${typed}\` is read as \`slide number\`, a field that counts itself` });
  }
  const pieces = pieceLines(base, file, text);
  for (const [k, was] of pieces) {
    if (was.line === "") lines[k] = noLanguage(lines[k] ?? "", { file, line: k + 1 }, noted);
    if (lines[k] !== was.line) lines[k] = factsApart(lines[k] ?? "", was.line, { file, line: k + 1 }, runs);
    if (lines[k] !== was.line) lines[k] = tidied(lines[k] ?? "", was.line, was.table);
    const [tail, shown] = [tailOf(lines[k] ?? ""), tailOf(was.line)];
    const led = tail === "" || tail === shown ? null : ledBy(tail);
    if (led !== null) {
      // Facts written over the words of a line leave it those words: a piece's line loses none by a fact.
      lines[k] = withFacts(lines[k] ?? "", led.facts, led.words === "" ? shown : led.words);
      noted.push({ at: { file, line: k + 1 }, note: said(led.facts, nameOf(lines[k] ?? "")) });
    }
    for (const [i, facts] of factsUnder(lines, k, was, pieces)) {
      const head = lines[k] ?? "";
      lines[k] = withFacts(head, facts, tailOf(head));
      lines[i] = "";
      noted.push({ at: { file, line: i + 1 }, note: said(facts, nameOf(head)) });
    }
    if (was.table && lines[k] !== was.line) lines[k] = forCells(lines[k] ?? "");
  }
  return { text: lines.join("\n"), noted };
}

/** The agent's files with each fact typed among a piece's words on the piece's own line, each noted. */
export function factsOnLines(
  base: DeckBase,
  files: ReadonlyMap<string, string>,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const out = new Map(files);
  const noted: Noted[] = [];
  const runs: Run[] = [];
  for (const [file, text] of files) {
    if (!file.startsWith("slides/") || text === base.files[file]) continue;
    const read = onLines(base, file, text, runs);
    out.set(file, read.text);
    noted.push(...read.noted);
  }
  return { files: out, noted: [...noted, ...runsSaid(runs)] };
}
