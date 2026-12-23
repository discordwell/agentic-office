// A person or a client whose name a change took out of a document's sentences, and that its properties still name: the
// author, who saved it last, the title, which "File, Info" shows to whoever gets the file. Said only where a sentence
// still stands without the name that it had, since a paragraph that went as a whole is no sign that a name was to go,
// and where nothing else in the file holds the name, a comment's or a tracked change's author included.
import type { OpenDocument } from "@agentic-office/contracts";
import { fileProperties, packageParts, type FileProperty } from "../../core/index.ts";
import { cut, listed, type Finding } from "./things.ts";

/** Two words or more, each with a capital: "Owen Trask", "Maud Quillfern". */
export const NAME: RegExp = /\p{Lu}[\p{L}\p{M}'’-]*(?:\s+\p{Lu}[\p{L}\p{M}'’-]*)+/gu;
const CAPITAL = /(?<![\p{L}\p{N}])\p{Lu}[\p{L}\p{M}'’-]+/gu;

/** What each property is called to a person, and in python-docx; none for the company, which it has no call for. */
const PROPERTIES: readonly { p: FileProperty; said: string; call?: string }[] = [
  { p: "author", said: "author", call: "author" },
  { p: "lastModifiedBy", said: "last saved by", call: "last_modified_by" },
  { p: "company", said: "company" },
  { p: "title", said: "title", call: "title" },
  { p: "subject", said: "subject", call: "subject" },
  { p: "keywords", said: "keywords", call: "keywords" },
  { p: "description", said: "comments", call: "comments" },
];

export const wordsOf = (line: string): string[] => [...new Set(line.toLowerCase().match(/[\p{L}\p{N}]+/gu))];

/** All a file says outside its properties, its attributes too. */
export function saysAll(doc: OpenDocument): string {
  return packageParts(doc)
    .flatMap((p) => (p.xml == null || p.name.startsWith("/docProps/") ? [] : [p.xml.text, p.xml.text.replace(/<[^>]*>/gu, "")]))
    .join("\n")
    .toLowerCase();
}

/** Whether a sentence stands in the new file with the name cut out of it, and no other name in its place. */
function cutOut(line: string, name: string, fresh: readonly string[]): boolean {
  const [own, had] = [wordsOf(line.replaceAll(name, " ")), new Set(line.match(CAPITAL)?.map((w) => w.toLowerCase()))];
  if (own.length < 4) return false;
  const stands = fresh.filter((l) => {
    const now = new Set(wordsOf(l));
    return own.filter((w) => now.has(w)).length >= own.length * 0.7;
  });
  return stands.length > 0 && stands.every((l) => (l.match(CAPITAL) ?? []).every((w) => had.has(w.toLowerCase()) || own.includes(w.toLowerCase()) || l.trimStart().startsWith(w)));
}

/** The new text's own first line, for a title that held the name; an empty one where that line is no title. */
function firstLine(now: readonly string[]): string {
  const first = now.find((l) => l.trim() !== "")?.trim() ?? "";
  return JSON.stringify(first.length <= 80 ? first : "");
}

/** `was` and `now`: the paragraphs of each file. */
export function propertiesLeft(doc: OpenDocument, was: readonly string[], now: readonly string[]): Finding[] {
  const properties = fileProperties(doc);
  const held = new Set(PROPERTIES.flatMap(({ p }) => properties[p]?.match(NAME) ?? []));
  const known = new Set(was);
  const fresh = now.filter((l) => !known.has(l));
  const gone = [...held].filter((name) => was.some((l) => l.includes(name) && cutOut(l, name, fresh)));
  if (gone.length === 0) return [];
  const all = saysAll(doc);
  const names = gone.filter((name) => !all.includes(name.toLowerCase()));
  if (names.length === 0) return [];
  const holding = PROPERTIES.filter(({ p }) => names.some((n) => properties[p]?.includes(n)));
  const mends = holding.map(({ call, said }) => (call === undefined ? `the ${said} in docProps/app.xml` : `\`doc.core_properties.${call} = ${call === "title" ? firstLine(now) : '""'}\``));
  return [
    {
      key: "left behind properties",
      at: "the file",
      seen: `its properties still name ${listed(names.map((n) => `"${cut(n, 40)}"`))} (${listed(holding.map((h) => h.said))}), which its text no longer does: whoever gets the file sees it under File, Info`,
      fix: `Where ${names.length === 1 ? "that name was" : "those names were"} to go, write those properties anew (python-docx: ${listed(mends)}, then save)`,
      rank: 3,
    },
  ];
}
