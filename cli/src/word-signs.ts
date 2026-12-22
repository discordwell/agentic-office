// Signs of Markdown and HTML typed on the new lines of a Word file's text, which its folder has another form for, put in
// the folder's file in that form before a save reads it, where they stood in the document as signs: a list item's `•`,
// `*` or `+`, a line of dashes for a rule across the page, `> ` before a quotation, a fence of backticks, a line of
// nothing but a page break, a note's words under the text, `[^1]: words`, and HTML's (html-signs.ts). A line the folder laid out, and a sign the document
// itself starts lines with, stay as they are.
import { existsSync, readFileSync } from "node:fs";
import { join } from "node:path";
import { ESCAPABLE } from "@agentic-office/contracts/marks";
import { folderText } from "@agentic-office/host/page-marks";
import { writeAtomic, type Paths } from "@agentic-office/host/state";
import { marksIn, signsRead, signsSaid, type SignForm } from "./html-signs.ts";
import { isBody } from "./layout.ts";
import { linesSaid } from "./typed-rows.ts";

const NOTES = "notes.md";
const FORM: SignForm = { lineBreak: "↵", noBreak: "⍽", words: (c) => (ESCAPABLE.has(c) ? `\\${c}` : c), marked: marksIn };
/** What a line may have before its marker: its anchor and its look. */
const LEAD = String.raw`(?:\{[0-9a-z]{6}\} )?(?:\[[^\]]*\] )?`;
const ITEM = new RegExp(String.raw`^(${LEAD})( *)([•◦▪*+]) +(?=\S)`, "u");
/** A row of underscores is a line to write on (typed-rules), no rule. */
const RULE = /^\s*(?:-{3,}|\*{3,}|(?:\* ){2,}\*|(?:- ){2,}-|\[(?:hr|rule|divider|horizontal (?:rule|line))\]|<hr ?\/?>)\s*$/iu;
const QUOTE = /^((?:\{[0-9a-z]{6}\} )?)> ?/u;
const FENCE = /^\s*```[\w+-]*\s*$/u;
/** A line that asks for a new page and has no words: the folder's, or a break's sign typed for one. */
const BREAK = /^\s*(?:\[page break before\]|⟦page break⟧|\\(?:pagebreak|newpage)|<div style="page-break-(?:after|before): ?always;?">\s*<\/div>|<!-- ?(?:page ?break|new ?page) ?-->)\s*$/iu;
/** A note to whoever reads the file, which no document shows. */
const REMARK = /^\s*<!--(?:(?!-->).)*-->\s*$/u;
/** An item to tick, `- [ ] Words` or `- [x] Words`. */
const TICK = /^((?:\{[0-9a-z]{6}\} )?)( *)[-*+] \[([ xX]?)\] (?=\S)/u;
/** A line's anchor, its look and the rest. */
const PARTS = /^(\{[0-9a-z]{6}\} )?(?:\[([^\]]*)\] )?(.*)$/u;
/** What starts a line that is no paragraph of words: a row, an atom's or one of what stands under a line. */
const OTHER = /^\s*(?:[|⟦↳]|$)/u;
const NOTE = /^\s*(\[\^\d+\]:) +\S/u;

interface Read {
  readonly lines: readonly (string | null)[];
  readonly said: readonly string[];
  readonly notes: readonly string[];
}

/** The lines `is` holds for and that the folder did not lay out, where none it laid out does. */
const newOnes = (lines: readonly string[], laid: readonly string[], is: (l: string) => boolean): number[] =>
  laid.some(is) ? [] : lines.flatMap((l, k) => (is(l) ? [k] : []));

/** The lines that start as an item with `•`, or with `*` or `+` further in or beside another such: one alone is a remark. */
function items(lines: readonly string[], laid: readonly string[]): number[] {
  const worded = lines.map((l, k) => ({ l, k })).filter(({ l }) => l.trim() !== "");
  const sign = (l: string | undefined): string | undefined => ITEM.exec(l ?? "")?.[3];
  return worded.flatMap(({ l, k }, i) => {
    const [, , gap = "", own] = ITEM.exec(l) ?? [];
    if (own === undefined || laid.some((x) => sign(x) === own)) return [];
    const beside = [worded[i - 1]?.l, worded[i + 1]?.l].some((x) => sign(x) !== undefined);
    return beside || gap !== "" || !/[*+]/u.test(own) ? [k] : [];
  });
}

/** Each line that asks for a new page over a line of words, by index, with that line's index and the line starting it. */
function pages(lines: readonly string[], laid: readonly string[]): { readonly k: number; readonly to: number; readonly line: string }[] {
  return lines.flatMap((l, k) => {
    if (!BREAK.test(l) || laid.includes(l)) return [];
    const to = lines.findIndex((x, i) => i > k && x.trim() !== "");
    const [, anchor = "", look, words = ""] = PARTS.exec(lines[to] ?? "") ?? [];
    if (OTHER.test(words) || BREAK.test(lines[to] ?? "")) return [];
    const starts = look?.includes("page break before") === true ? look : [...(look === undefined ? [] : [look]), "page break before"].join(" · ");
    return [{ k, to, line: `${anchor}[${starts}] ${words}` }];
  });
}

/** `laid`: the text's lines as the folder laid them out; `notes`: what notes.md holds. */
function markdownRead(lines: readonly string[], laid: readonly string[], notes: string): Read {
  const out: (string | null)[] = [...lines];
  const said: string[] = [];
  const of = (at: readonly number[]): string => linesSaid(at.map((k) => k + 1));
  const ticks = lines.flatMap((l, k) => (TICK.test(l) && !laid.includes(l) ? [k] : []));
  for (const k of ticks) out[k] = (lines[k] ?? "").replace(TICK, (_, lead: string, gap: string, x: string) => `${lead}${gap.length > 1 ? `[indent ${gap.length * 9} pt] ` : ""}${x.trim() === "" ? "☐" : "☒"} `);
  if (ticks.length > 0) said.push(`${of(ticks)} read as boxes to tick, \`☐ Words\``);
  const remarks = lines.flatMap((l, k) => (REMARK.test(l) && !BREAK.test(l) && !laid.includes(l) ? [k] : []));
  for (const k of remarks) out[k] = null;
  if (remarks.length > 0) said.push(`${of(remarks)} left out: a comment in <!-- --> would stand in the text as words`);
  const listed = items(lines, laid).filter((k) => !ticks.includes(k));
  for (const k of listed) {
    // A hollow sign with no spaces before it is an item of the level under.
    out[k] = (lines[k] ?? "").replace(ITEM, (_, lead: string, gap: string, s: string) => `${lead}${gap === "" && s === "◦" ? "  " : gap}- `);
  }
  if (listed.length > 0) said.push(`${of(listed)}, typed with a sign before the words, read as a list's items, \`- Words\``);
  // Under a line that bars part, dashes may be a table's.
  const rules = newOnes(lines, laid, (l) => RULE.test(l)).filter((k) => lines[k - 1]?.includes("|") !== true);
  for (const k of rules) out[k] = "[bottom rule]";
  if (rules.length > 0) said.push(`${of(rules)} read as a rule across the page, \`[bottom rule]\``);
  const quoted = newOnes(lines, laid, (l) => QUOTE.test(l));
  for (const k of quoted) {
    const words = (lines[k] ?? "").replace(QUOTE, "").trim();
    out[k] = words === "" ? null : (lines[k] ?? "").replace(QUOTE, "$1[Quote] ");
  }
  if (quoted.length > 0) said.push(`${of(quoted)}, typed with > before the words, read as a quotation, \`[Quote] Words\``);
  const fences = newOnes(lines, laid, (l) => FENCE.test(l));
  for (const k of fences) out[k] = null;
  if (fences.length > 0) said.push(`${of(fences)} of backticks left out: they would stand in the text`);
  const broken = pages(out.map((l) => l ?? ""), laid);
  for (const { k, to, line } of broken) [out[k], out[to]] = [null, line];
  if (broken.length > 0) said.push(`${of(broken.map((b) => b.k))} read as the page the line under starts, \`[page break before] Words\``);
  const noted = lines.flatMap((l, k) => {
    const mark = NOTE.exec(l)?.[1];
    return mark === undefined || laid.includes(l) || notes.includes(mark) ? [] : [k];
  });
  for (const k of noted) out[k] = null;
  if (noted.length > 0) said.push(`${of(noted)} read as the words of a footnote, which stand in ${NOTES}`);
  return { lines: out, said, notes: noted.map((k) => (lines[k] ?? "").trim()) };
}

/** Puts the text's files with such signs as the folder reads them, and says what a save says of them. */
export function wordSignsRead(p: Paths, base: ReadonlyMap<string, string>): string[] {
  const held = [...base].filter(([path]) => isBody(path) || path === NOTES).map(([, text]) => text).join("\n");
  const at = join(p.folder, NOTES);
  return [...new Set([...base.keys(), NOTES])].flatMap((path) => {
    const file = join(p.folder, path);
    if ((!isBody(path) && path !== NOTES) || !existsSync(file)) return [];
    const [was, now] = [base.get(path) ?? "", folderText(file)];
    if (now === was) return [];
    const laid = new Set(was.split("\n"));
    const html = signsRead(now.split("\n"), (l) => !laid.has(l), held, FORM);
    const notes = existsSync(at) ? readFileSync(at, "utf8") : "";
    const read = isBody(path) ? markdownRead(html.lines, held.split("\n"), notes) : { lines: html.lines, said: [], notes: [] };
    const next = read.lines.filter((l) => l !== null).join("\n");
    if (next !== now) writeAtomic(file, next);
    if (read.notes.length > 0) writeAtomic(at, `${notes.trimEnd()}${notes.trim() === "" ? "" : "\n"}${read.notes.join("\n")}\n`);
    const signs = signsSaid(html.read);
    return [...read.said, ...(signs === "" ? [] : [signs])].map((s) => `${path}: ${s}.`);
  });
}
