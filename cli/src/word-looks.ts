// The looks of a Word file's [ ] typed another way than the folder writes them, `[center]`, `[space after 12pt]`, `[red]`,
// put in the folder's file in its words before a save reads it (typed-look.ts), on the lines the folder did not lay out.
// Two [ ] side by side before a line's words are one. A word that names a style of the document is that style.
import { existsSync } from "node:fs";
import { join } from "node:path";
import { folderText } from "@agentic-office/host/page-marks";
import { writeAtomic, type Paths } from "@agentic-office/host/state";
import { allLooks, lookTyped } from "@agentic-office/service/folder/docx/parse";
import { isBody } from "./layout.ts";

/** A line's anchor and marker, the [ ] after them, and the rest, which starts no object's line. */
const LINE = /^((?:\{[0-9a-z]{6}\} )?(?: *- |#{1,9} )?)\[([^\]^][^\]]*)\](?= (?!⟦)|$)(.*)$/u;
const NEXT = /^ \[([^\]^][^\]]*)\](?= \S)/u;
const CELL = /((?:^|\} |^ +| )\| )\[([^\]^][^\]]*)\](?= )/gu;
const ROW = /^ *(?:\{[0-9a-z]{6}\} )?\| /u;

/** The names the document's styles go by, in small letters: those styles.md lists and every word of a [ ] laid out. */
function styleNames(base: ReadonlyMap<string, string>): ReadonlySet<string> {
  const names = [...base].flatMap(([path, text]) => [
    ...[...text.matchAll(/\[([^\]\n]+)\]/gu)].flatMap(([, words = ""]) => words.split(" · ")),
    ...(path === "styles.md" ? [...text.matchAll(/^\S.*? {2,}([^·\n]+?) · /gmu)].map(([, name = ""]) => name) : []),
  ]);
  return new Set(names.map((n) => n.trim().toLowerCase()));
}

interface Read {
  readonly line: number;
  readonly typed: string;
  readonly as: string;
}

/** What a save says of the looks read in one file. */
function said(path: string, read: readonly Read[]): string[] {
  const kinds = [...new Map(read.map((r) => [r.typed, r]))].map(([, r]) => r);
  const [first] = kinds;
  if (first === undefined) return [];
  const more = kinds.slice(1, 5).map((r) => `\`[${r.typed}]\` as \`[${r.as}]\``);
  const rest = kinds.length > 5 ? ` and ${kinds.length - 5} more` : "";
  return [`${path} line ${first.line}: \`[${first.typed}]\` read as \`[${first.as}]\`${more.length === 0 ? "" : `, ${more.join(", ")}${rest}`}.`];
}

/** Puts such looks of the folder's text in its words, and says what a save says of them. */
export function wordLooksRead(p: Paths, base: ReadonlyMap<string, string>): string[] {
  const names = styleNames(base);
  const typed = (words: string): string | null => lookTyped(words, (n) => names.has(n.toLowerCase()));
  return [...base.keys()].filter((path) => isBody(path) || path === "header-footer.md" || path === "notes.md").flatMap((path) => {
    const file = join(p.folder, path);
    if (!existsSync(file)) return [];
    const now = folderText(file);
    if (now === base.get(path)) return [];
    const laid = new Set((base.get(path) ?? "").split("\n"));
    const read: Read[] = [];
    const looked = (words: string, k: number): string => {
      const as = typed(words);
      if (as !== null) read.push({ line: k + 1, typed: words, as });
      return as ?? words;
    };
    const lineRead = (line: string, k: number): string => {
      if (laid.has(line) || !line.includes("[")) return line;
      if (ROW.test(line)) return line.replace(CELL, (_, before: string, words: string) => `${before}[${looked(words, k)}]`);
      const [, lead = "", words = "", after = ""] = LINE.exec(line) ?? [];
      if (words === "") return line;
      let [look, rest] = [looked(words, k), after];
      for (let m = NEXT.exec(rest); isBody(path) && m !== null; m = NEXT.exec(rest)) {
        const more = typed(m[1] ?? "") ?? m[1] ?? "";
        if (!allLooks(more)) break;
        read.push({ line: k + 1, typed: `${words}] [${m[1] ?? ""}`, as: `${look} · ${more}` });
        [look, rest] = [`${look} · ${more}`, rest.slice(m[0].length)];
      }
      return `${lead}[${look}]${rest}`;
    };
    const lines = now.split("\n").map(lineRead);
    if (read.length > 0) writeAtomic(file, lines.join("\n"));
    return said(path, read);
  });
}
