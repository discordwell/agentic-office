// The folder's own marks typed where they would stand in the document as words. `****`, what is left where bold words are
// taken out from between their marks, marks nothing and goes. A line's `[Title]` typed behind the `**` its words start
// with is the line's, `**[Title] Words**` for `[Title] **Words**`. A `[Title]` behind a line break is none's: a style is a
// whole line's, and a save says that it stands as words. A line the folder laid out stays as it is, and so do four stars
// that the document has itself, as after a hotel's name, or that stand for figures, as in "**** 1234".
import { existsSync } from "node:fs";
import { join } from "node:path";
import { folderText } from "@agentic-office/host/page-marks";
import { writeAtomic, type Paths } from "@agentic-office/host/state";
import { emptyMarksOut, emptySaid, linesSaid } from "@agentic-office/service/ao";
import { allLooks, lookTyped } from "@agentic-office/service/folder/docx/parse";
import { isBody } from "./layout.ts";
import { styleNames } from "./word-looks.ts";

/** A line's anchor, its look and its marker, then the marks its words start with, the [ ] behind them, and the words. */
const BEHIND = /^((?:\{[0-9a-z]{6}\} )?)(?:\[([^\]^][^\]]*)\] )?((?: *- |#{1,9} )?)(\*{1,3})\[([^\]^][^\]]*)\](\*{1,3})? ?(?=[^\s[*])(.*)$/u;
const ROW = /^ *(?:\{[0-9a-z]{6}\} )?\| /u;
const AFTER_BREAK = /↵ *\*{0,3}\[([^\]^][^\]]*)\]\*{0,3} (?=[^\s[])/gu;

interface Behind {
  readonly line: number;
  readonly mark: string;
}

/** The line, or the words of one cell, with a look or a style typed behind the marks of its first words before them. */
function broughtOut(text: string, isMark: (words: string) => boolean): { readonly text: string; readonly mark: string } | null {
  const [, anchor = "", look, marker = "", open = "", words = "", close, rest = ""] = BEHIND.exec(text) ?? [];
  if (words === "" || !isMark(words) || (close !== undefined && close !== open)) return null;
  // The style of a list's item or a heading is its marker's.
  if ((marker !== "" && !allLooks(words)) || (look !== undefined && !allLooks(look))) return null;
  const own = look === undefined ? words : `${words} · ${look}`;
  const said = close === undefined ? `${open}${rest}` : rest;
  return { text: marker === "" ? `${anchor}[${own}] ${said}` : `${anchor}${look === undefined ? "" : `[${look}] `}${marker}[${words}] ${said}`, mark: `${open}[${words}]` };
}

/** Puts such marks of a Word file's text where they mark, and says what a save says of them. */
export function astrayMarksRead(p: Paths, base: ReadonlyMap<string, string>): string[] {
  const names = styleNames(base);
  const isStyle = (n: string): boolean => names.has(n.toLowerCase());
  const isMark = (words: string): boolean => (lookTyped(words, isStyle) ?? words).split(" · ").every((w) => isStyle(w) || allLooks(w));
  const held = [...base.values()].join("\n");
  return [...base.keys()].filter((path) => isBody(path) || path === "header-footer.md" || path === "notes.md").flatMap((path) => {
    const file = join(p.folder, path);
    if (!existsSync(file)) return [];
    const [was, now] = [base.get(path) ?? "", folderText(file)];
    if (now === was) return [];
    const laid = new Set(was.split("\n"));
    const typed = (l: string): boolean => !laid.has(l);
    const empty = emptyMarksOut(now.split("\n"), typed, held);
    const behind: Behind[] = [];
    const broken: Behind[] = [];
    const lines = empty.lines.map((l, k) => {
      if (!isBody(path) || !l.includes("[") || !typed(l)) return l;
      const out = (part: string): string => {
        const read = broughtOut(part, isMark);
        if (read !== null) behind.push({ line: k + 1, mark: read.mark });
        return read?.text ?? part;
      };
      const next = ROW.test(l) ? l.split(/( \| |^ *(?:\{[0-9a-z]{6}\} )?\| )/u).map((part, i) => (i % 2 === 1 ? part : out(part))).join("") : out(l);
      for (const [, words = ""] of next.matchAll(AFTER_BREAK)) if (isMark(words)) broken.push({ line: k + 1, mark: `[${words}]` });
      return next;
    });
    if (lines.join("\n") !== now) writeAtomic(file, lines.join("\n"));
    const each = (all: readonly Behind[]): [string, readonly Behind[]][] => [...Map.groupBy(all, (b) => b.mark)];
    return [
      ...(empty.at.length === 0 ? [] : [emptySaid(empty.at)]),
      ...each(behind).map(([mark, all]) => `\`${mark}\` on ${linesSaid(all.map((b) => b.line))} read as \`${mark.replace(/^\*+/u, "")}\` before the words, where a line's look and style go`),
      ...each(broken).map(([mark, all]) => `\`${mark}\` on ${linesSaid(all.map((b) => b.line))} stands in the document as words, since it is behind a line break and a look or a style is a whole line's: put the words it is for on a line of their own`),
    ].map((s) => `${path}: ${s}.`);
  });
}
