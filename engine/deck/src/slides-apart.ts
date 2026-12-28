// Several slides typed in one file, each under a head line of its own, `# slide · layout "Title Only"`, as a Markdown
// deck is written: each goes into a file of its own, in their order, before a save reads the folder, which holds a file
// a slide. In one file the last slide's title and content took the place of the others', whose words were lost.
import type { Noted } from "./change.ts";
import type { DeckBase } from "./folder.ts";

const HEAD = /^#\s*(?:\{([0-9a-z]+)\}\s*)?slide\b/iu;
const RULE = /^\s*(?:-{3,}|\*{3,}|_{3,})\s*$/u;

/** A slide's lines with no blank lines or dashes round them, which part it from the ones beside it. */
function trimmed(lines: readonly string[]): readonly string[] {
  const own = (l: string): boolean => l.trim() !== "" && !RULE.test(l);
  return lines.slice(Math.max(0, lines.findIndex(own)), lines.findLastIndex(own) + 1);
}

/** The lines of each slide typed in a file; the file's own alone where it holds one. */
function slidesIn(text: string, base: DeckBase): readonly (readonly string[])[] {
  const lines = text.split("\n");
  const heads = lines.flatMap((l, k) => {
    const m = HEAD.exec(l);
    return m === null || base.slides.some((s) => s.anchor === m[1]) ? [] : [k];
  });
  const first = lines.findIndex((l) => l.trim() !== "" && !RULE.test(l));
  const cuts = heads.filter((k) => k > first);
  return first < 0 || cuts.length === 0 || !HEAD.test(lines[first] ?? "")
    ? [lines]
    : [first, ...cuts].map((k, i) => trimmed(lines.slice(k, cuts[i])));
}

/** `count` names that sort right after `file`, `slides/02a.md` after `slides/02-a1b2c3.md` where none is so named. */
function namesAfter(file: string, count: number, names: readonly string[]): readonly string[] {
  const stem = file.replace(/\.md$/u, "");
  const short = stem.replace(/-[0-9a-z]+$/u, "");
  const free = short !== stem && !names.some((f) => /^[a-z]/iu.test(f.slice(short.length)) && f.startsWith(short));
  const letters = (k: number): string => `${"z".repeat(Math.floor(k / 25))}${String.fromCodePoint(97 + (k % 25))}`;
  return Array.from({ length: count }, (_, k) => `${free ? short : stem}${letters(k)}.md`);
}

/** The folder's files with each slide typed in another's file in one of its own, and what the save says of it. */
export function slidesApart(
  given: ReadonlyMap<string, string>,
  base: DeckBase,
): { readonly files: ReadonlyMap<string, string>; readonly noted: readonly Noted[] } {
  const files = new Map(given);
  const noted = [...given].flatMap(([file, text]): Noted[] => {
    if (!file.startsWith("slides/") || text === base.files[file]) return [];
    const [own = [], ...others] = slidesIn(text, base);
    if (others.length === 0) return [];
    const names = namesAfter(file, others.length, [...given.keys()]);
    others.forEach((lines, k) => files.set(names[k] ?? "", `${lines.join("\n")}\n`));
    files.set(file, `${own.join("\n")}\n`);
    return [{ at: { file, line: 1 }, note: `the ${others.length + 1} slides typed in this file are read as a file each, the others ${names.join(", ")}` }];
  });
  return { files, noted };
}
