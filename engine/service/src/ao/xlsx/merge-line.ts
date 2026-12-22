// Cells merged into one, or parted again: `merge A1:D1` and `unmerge A1:D1` typed in a sheet's file, a range more or
// less on its `# merged: A1:D1, A4:A6` line, that line taken out, and `merged` as a word of a look line of format.md.
import { formatA1, parseA1, type Area } from "@agentic-office/types";
import { problem, type Ctx } from "./diff-ctx.ts";
import type { From, SheetEdit } from "./edits.ts";
import type { Parsed } from "./parse.ts";

const FACT = /^#\s*merged(?: cells)?:\s*(.*)$/iu;
const ASK = /^#?\s*(merge|merged|unmerge|unmerged|split)(?: cells)?( (?:and|&) cent(?:er|re)(?:ed|d)?)?:? (?=\$?[A-Z]{1,3}\$?\d)(.+)$/iu;
const WORD = /^(?:(merged?)( (?:and|&) cent(?:er|re)(?:ed|d)?)?|unmerged?|not merged|no merge)$/iu;
const FORMS = "`merge A1:D1` or `unmerge A1:D1`";

const a1 = (a: Area): string => formatA1(a, null);

/** The ranges a line names, parted by commas or spaces; null where a part is none. */
function rangesOf(text: string): Area[] | null {
  const parts = text.replace(/ and \d+ more$/u, "").split(/\s*[,;·]\s*|\s+(?:and\s+)?/u).filter((x) => x !== "");
  const read = parts.map((x) => parseA1(x.replaceAll("$", "").toUpperCase()));
  const areas = read.flatMap((x) => (x.ok && x.sheet === null ? [x.range] : []));
  return areas.length === parts.length ? areas : null;
}

const mergeEdits = (sheet: string, areas: readonly Area[], on: boolean, from: Omit<From, "after">): SheetEdit[] =>
  areas.map((a) => ({
    kind: "rule",
    sheet,
    rule: { kind: "merge", from: on ? [] : [a], to: on ? [a] : [] },
    from: { ...from, after: `${a1(a)} ${on ? "merged" : "unmerged"}` },
  }));

/** Whether a line asks for cells to be merged or parted, in whichever file it is typed. */
export const isMergeAsk = (line: string): boolean => ASK.test(line.trim());

/** The words a look's line has for merged cells, `merged and centered` as two; null for a word of another kind. */
export function mergeWord(word: string): { readonly on: boolean; readonly centred: boolean } | null {
  const m = WORD.exec(word);
  return m === null ? null : { on: m[1] !== undefined, centred: m[2] !== undefined };
}

/** What such a word asks of the cells of `range`. */
export const mergeWordEdits = (sheet: string, range: Area, on: boolean, from: Omit<From, "after">): SheetEdit[] => mergeEdits(sheet, [range], on, from);

/** The layout's line of the sheet's merges. */
function baseLine(c: Ctx): { readonly text: string; readonly line: number } | null {
  const lines = c.base.text.split("\n");
  const k = lines.findIndex((l) => FACT.test(l));
  return k < 0 ? null : { text: lines[k] ?? "", line: k + 1 };
}

/** A line read as one that merges cells or parts them: its edits, or why it is none; false for any other line. */
export function onMergeLine(c: Ctx, p: Extract<Parsed, { readonly kind: "fact" | "unknown" }>): boolean {
  const text = p.text.trim();
  const from = { file: c.path, lines: [p.line], before: "" };
  const fact = FACT.exec(text);
  const ask = fact === null ? ASK.exec(text) : null;
  if (fact === null && ask === null) return false;
  const base = baseLine(c);
  if (fact !== null && base?.text.trim() === text) return true;
  const areas = rangesOf(fact?.[1] ?? ask?.[3] ?? "");
  if (areas === null) {
    problem(c, p, p.text, `it names no range of cells: write ${FORMS}`);
    return true;
  }
  if (ask !== null) {
    c.edits.push(...mergeEdits(c.sheet, areas, /^merge/iu.test(ask[1] ?? ""), from));
    if (ask[2] !== undefined)
      for (const a of areas) c.edits.push({ kind: "look", sheet: c.sheet, target: { range: a1(a), align: "center" }, from: { ...from, after: `${a1(a)} centered` } });
    return true;
  }
  const was = new Set(rangesOf(FACT.exec(base?.text ?? "")?.[1] ?? "")?.map(a1));
  const now = new Set(areas.map(a1));
  const of = { ...from, before: base?.text ?? "" };
  c.edits.push(...mergeEdits(c.sheet, c.base.merges.filter((m) => was.has(a1(m)) && !now.has(a1(m))), false, of));
  c.edits.push(...mergeEdits(c.sheet, areas.filter((a) => !was.has(a1(a))), true, of));
  return true;
}

const facts = (lines: readonly string[]): string[] => lines.map((l) => l.trim()).filter((l) => /^# /u.test(l));

/**
 * The merges' own line taken out of the file, which parts them. A file that has lost other `#` lines with it may be one
 * written anew without them, which says nothing of its merges: they stay.
 */
export function onMergesGone(c: Ctx, lines: readonly string[]): void {
  const was = baseLine(c);
  const now = facts(lines);
  if (was === null || now.some((l) => FACT.test(l))) return;
  if (facts(c.base.text.split("\n")).some((l) => l !== was.text.trim() && !now.includes(l))) return;
  c.edits.push(...mergeEdits(c.sheet, c.base.merges, false, { file: c.path, lines: [was.line], before: was.text, gone: true }));
}
