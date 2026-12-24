// A client, a person or a thing that a change gave another name all through a file's text, and that the file's title,
// subject, keywords or comments still call by the old one, where "File, Info" and a browser's tab show it. Not the
// author, who saved it last or the company: those are whose file it is, whatever name in its text is another now.
import type { OpenDocument } from "@agentic-office/contracts";
import { fileProperties, type FileProperty } from "../../core/index.ts";
import { NAME, saysAll, wordsOf } from "./properties-left-behind.ts";
import { cut, listed, type Finding } from "./things.ts";

/** How each kind of file's library calls the properties; openpyxl has its own word for the comments. */
const LIBRARY = {
  word: { of: "doc.core_properties", name: "python-docx", description: "comments" },
  deck: { of: "prs.core_properties", name: "python-pptx", description: "comments" },
  book: { of: "wb.properties", name: "openpyxl", description: "description" },
} as const;
type Held = Extract<FileProperty, "title" | "subject" | "keywords" | "description">;
export const HELD: readonly Held[] = ["title", "subject", "keywords", "description"];
export type Kind = keyof typeof LIBRARY;
export const nameOf = (p: Held): string => (p === "description" ? "comments" : p);
/** The line that writes a property, in the library of the file's kind: `doc.core_properties.title = "Offer"`. */
const lineOf = (kind: Kind, p: Held, value: string): string => `\`${LIBRARY[kind].of}.${p === "description" ? LIBRARY[kind].description : p} = ${JSON.stringify(value)}\``;
/** Those lines with the name of that library before them. */
export const mendsOf = (kind: Kind, lines: readonly (readonly [Held, string])[]): string =>
  `${LIBRARY[kind].name}: ${listed(lines.map(([p, value]) => lineOf(kind, p, value)))}, then save`;
/** The end of a firm's name, which the text's short name leaves out. */
const FIRM = /^(?:ltd|limited|llp|llc|plc|inc|corp|gmbh|ag|bv|sa)\b/iu;
/** Another name: a few words, the first and most of the others with a capital. */
const OTHER = /^\p{Lu}[\p{L}\p{M}'’-]+(?:\s+(?:(?:of|the|and|de|van|von|der|&)\s+)*\p{Lu}[\p{L}\p{M}'’-]*){0,4}$/u;
/** Fewer words than these beside a name do not tell a sentence. */
const SENTENCE = 4;

/** The longest run of a property's capitals that the old text has: "Quillfern Sails" of "Offer Quillfern Sails". */
function nameIn(value: string, was: readonly string[]): string[] {
  return (value.match(NAME) ?? []).flatMap((run) => {
    const parts = run.split(/\s+/u);
    const runs = parts.flatMap((_, i) => parts.slice(i + 1).map((__, k) => ({ text: parts.slice(i, i + k + 2).join(" "), next: parts[i + k + 2] ?? "" })));
    const had = runs.toSorted((a, b) => b.text.length - a.text.length).find(({ text }) => was.some((l) => l.includes(text)));
    return had === undefined || FIRM.test(had.next) ? [] : [had.text];
  });
}

/** What stands in `now` wherever `line` had `name`, where nothing else of the line changed. */
function inPlace(line: string, name: string, now: string): string | null {
  const [first, times] = [line.indexOf(name), line.split(name).length - 1];
  const put = now.slice(first, first + name.length + (now.length - line.length) / times);
  return OTHER.test(put) && line.replaceAll(name, put) === now ? put : null;
}

/** The one name that took the place of `name` in every sentence that still stands; null where there is none, or two. */
function renamed(name: string, was: readonly string[], fresh: readonly string[]): string | null {
  const lines = was.filter((l) => l.includes(name)).map((line) => ({ line, own: wordsOf(line.replaceAll(name, " ")) }));
  const sentences = lines.filter(({ own }) => own.length >= SENTENCE);
  const [put, ...more] = new Set(sentences.flatMap(({ line }) => fresh.flatMap((l) => inPlace(line, name, l) ?? [])));
  if (put === undefined || more.length > 0) return null;
  const agrees = sentences.every(({ own }) => {
    const stands = fresh.filter((l) => {
      const has = new Set(wordsOf(l));
      return own.filter((w) => has.has(w)).length >= own.length * 0.7;
    });
    return stands.length === 0 || stands.some((l) => l.includes(put));
  });
  return agrees ? put : null;
}

/** `was` and `now`: the paragraphs or cells of each file. */
export function propertiesRenamed(doc: OpenDocument, was: readonly string[], now: readonly string[], kind: Kind): Finding[] {
  const properties = fileProperties(doc);
  const named = HELD.flatMap((p) => nameIn(properties[p] ?? "", was).map((name) => ({ p, name })));
  if (named.length === 0) return [];
  const known = new Set(was);
  const fresh = now.filter((l) => !known.has(l));
  const puts = new Map([...new Set(named.map((n) => n.name))].flatMap((name) => {
    const put = renamed(name, was, fresh);
    return put === null ? [] : [[name, put] as const];
  }));
  if (puts.size === 0) return [];
  const all = saysAll(doc);
  return [...puts].flatMap(([name, put]): Finding[] => {
    const held = [...new Set(named.filter((n) => n.name === name && !(properties[n.p] ?? "").includes(put)).map((n) => n.p))];
    if (held.length === 0 || all.includes(name.toLowerCase())) return [];
    const mends = mendsOf(kind, held.map((p) => [p, (properties[p] ?? "").replaceAll(name, put)] as const));
    return [
      {
        key: `properties renamed ${name}`,
        at: "the file",
        seen: `its ${listed(held.map(nameOf))} (File, Info) still ${held.length === 1 && held[0] !== "keywords" && held[0] !== "description" ? "says" : "say"} "${cut(name, 40)}", where its text now says "${cut(put, 40)}" each time`,
        fix: `Write the new name there too (${mends})`,
        rank: 2,
      },
    ];
  });
}
