// The looks of a Word file's [ ] typed another way than the folder writes them, `[center]`, `[space after 12pt]`, `[red]`,
// put in the folder's file in its words before a save reads it (typed-look.ts), on the lines the folder did not lay out.
// Two [ ] side by side before a line's words are one. A word that names a style of the document is that style. The items
// of a style's line of styles.md, `space after 6 pt` or `center`, are read by the same words.
import { existsSync } from "node:fs";
import { join } from "node:path";
import { holdsRuleWidth } from "@agentic-office/contracts/marks";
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
export function styleNames(base: ReadonlyMap<string, string>): ReadonlySet<string> {
  const names = [...base].flatMap(([path, text]) => [
    ...[...text.matchAll(/\[([^\]\n]+)\]/gu)].flatMap(([, words = ""]) => words.split(" · ")),
    ...(path === "styles.md" ? [...text.matchAll(/^\S.*? {2,}([^·\n]+?) · /gmu)].map(([, name = ""]) => name) : []),
  ]);
  return new Set(names.map((n) => n.trim().toLowerCase()));
}

/** A style's line of styles.md: the marker or tag its lines take, spaces, and its look; a table style's has another. */
const STYLE = /^(?!table )(?:no marker|\S+(?: \S+)*) {2,}\S.* · /u;
/** A face as such a line has it, `Georgia 20 bold`. */
const OWN_FACE = /^\p{Lu}.* \d+(?:\.\d+)?(?: (?:bold|italic|underlined))*$/u;
const KINDS: readonly (readonly [string, RegExp])[] = [
  ["line", /^line \d/u],
  ["before", / pt before$/u],
  ["after", / pt after$/u],
  ["colour", /^colour /u],
  ["align", /^(?:centered|justified|(?:left|right)-aligned)$/u],
  ["face", /^\p{Lu}.* \d+(?:\.\d+)?(?: pt)?(?: (?:bold|italic|underlined))*$/u],
];
const kindOf = (item: string): string | undefined => KINDS.find(([, form]) => form.test(item))?.[0];
/**
 * A style's line with each item typed another way in the folder's words, but for one `was` holds, which goes where the
 * line has another of its kind typed beside it; `looked`: what puts one so.
 */
function styleLine(line: string, was: ReadonlySet<string>, looked: (words: string) => string): string {
  if (!STYLE.test(line)) return line;
  const itemRead = (i: string): string => {
    const as = was.has(i) || OWN_FACE.test(i) ? null : lookTyped(i, () => false);
    return as !== null && (allLooks(as) || holdsRuleWidth(as)) ? looked(i) : i;
  };
  const [name = "", ...items] = line.split(" · ");
  const read = items.map(itemRead);
  const typed = new Set(read.flatMap((as, k) => (was.has(items[k] ?? "") ? [] : as.split(" · ").flatMap((i) => kindOf(i) ?? []))));
  return [name, ...read.filter((as, k) => !was.has(items[k] ?? "") || !typed.has(kindOf(as) ?? ""))].join(" · ");
}

interface Read {
  readonly line: number;
  readonly typed: string;
  readonly as: string;
}

/** What a save says of the looks read in one file; a style's line has them with no [ ]. */
function said(path: string, read: readonly Read[]): string[] {
  const [open, close] = path === "styles.md" ? ["`", "`"] : ["`[", "]`"];
  const kinds = [...new Map(read.map((r) => [r.typed, r]))].map(([, r]) => r);
  const [first] = kinds;
  if (first === undefined) return [];
  const more = kinds.slice(1, 5).map((r) => `${open}${r.typed}${close} as ${open}${r.as}${close}`);
  const rest = kinds.length > 5 ? ` and ${kinds.length - 5} more` : "";
  return [`${path} line ${first.line}: ${open}${first.typed}${close} read as ${open}${first.as}${close}${more.length === 0 ? "" : `, ${more.join(", ")}${rest}`}.`];
}

/** Puts such looks of the folder's text in its words, and says what a save says of them. */
export function wordLooksRead(p: Paths, base: ReadonlyMap<string, string>): string[] {
  const names = styleNames(base);
  const typed = (words: string): string | null => lookTyped(words, (n) => names.has(n.toLowerCase()));
  return [...base.keys()].filter((path) => isBody(path) || path === "header-footer.md" || path === "notes.md" || path === "styles.md").flatMap((path) => {
    const file = join(p.folder, path);
    if (!existsSync(file)) return [];
    const now = folderText(file);
    if (now === base.get(path)) return [];
    const laid = new Set((base.get(path) ?? "").split("\n"));
    const read: Read[] = [];
    const items = new Set((base.get(path) ?? "").split("\n").flatMap((l) => l.split(" · ")));
    const looked = (words: string, k: number): string => {
      const as = typed(words);
      if (as !== null) read.push({ line: k + 1, typed: words, as });
      return as ?? words;
    };
    const lineRead = (line: string, k: number): string => {
      if (path === "styles.md" && !laid.has(line)) return styleLine(line, items, (w) => looked(w, k));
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
    if (lines.join("\n") !== now) writeAtomic(file, lines.join("\n"));
    return said(path, read);
  });
}
