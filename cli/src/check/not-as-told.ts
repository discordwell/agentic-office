// Words that a reply quotes as what a document says now, and that stand in none: a script that writes a document anew
// from the old file loses what an earlier run had put there, and the reply tells of both. Looked for in every part of
// the Word files and decks, with struck words and without; silent for a quote with something left out, for a label that
// Word counts by itself, where the same words stand with other numbers, for a turn that changed a workbook or a PDF,
// whose words are not all in the file as they are read, and where the reply may speak of a page of text or of code that
// the session wrote or that it names.
import { readFileSync, statSync } from "node:fs";
import { basename, resolve } from "node:path";
import { decodeText, DEFAULT_LIMITS, openPackage, packageParts, partXml } from "@agentic-office/service/core";
import { bytesOf, kindOf } from "./kinds.ts";

/** Fewer words than these may be any: "now reads "Yes"" is told of a tick. */
const WORDS = 3;
const QUOTED = String.raw`(?:"([^"\n]{8,240})"|“([^”\n]{8,240})”)`;
/** What makes a change one that is only thought of: "could be changed to", "if it now reads". */
const THOUGHT = String.raw`(?<!\b(?:be|not|n't|if|when|once|until|should|would|could|must|can|may|might|will)\s(?:\w+\s)?)`;
const NOW_SAYS = new RegExp(String.raw`${THOUGHT}\bnow (?:says?|reads?):? ${QUOTED}`, "giu");
const CHANGED_TO = new RegExp(
  String.raw`${THOUGHT}\b(?:changed|reworded|corrected|updated|rewrote|edited|revised|amended) (?:[^."“”\n]{0,60} )?(?:(?:"[^"\n]{1,240}"|“[^”\n]{1,240}”) )?to (?:say |read )?${QUOTED}`,
  "giu",
);
const LEFT_OUT = /…|\.{3}|[[\]{}<>]/u;
/** A file's name in a reply; and the most bytes of one that is read as text. */
const NAMED = /[\p{L}\p{N}_@./-]+\.[a-z]\w{0,7}\b/giu;
const TEXT = 2_000_000;
const COUNTED = /^(?:(?:\p{L}|[ivxl]+)[.)]|\(\w+\)|(?:appendix|annex|schedule|figure|table|section|article|part|chapter|clause|exhibit|page|slide|step|item|note)\b)/iu;

const wordsOf = (s: string): string[] => s.normalize("NFKC").toLowerCase().match(/[\p{L}\p{N}]+/gu) ?? [];
const run = (words: readonly string[]): string => words.join("");
const unnumbered = (words: readonly string[]): string => run(words.filter((w) => /\p{L}/u.test(w)));

/** What `reply` quotes so, each once. */
function quoted(reply: string): string[] {
  const all = [NOW_SAYS, CHANGED_TO].flatMap((how) => [...reply.matchAll(how)].map((m) => m[1] ?? m[2] ?? ""));
  return [...new Set(all)].filter((q) => wordsOf(q).length >= WORDS && !LEFT_OUT.test(q) && !COUNTED.test(q));
}

const STRUCK = /<w:(del|moveFrom)(?:\s[^>]*[^/>])?>.*?<\/w:\1>/gsu;
const FIELD_CODE = /<w:(instrText|delInstrText)\b[^>]*>[^<]*<\/w:\1>/gu;
/** The words of a file's parts, each part once as it stands, once less what is struck, and with what its attributes say; null for one that is not read. */
function saidIn(path: string): string[][] | null {
  const read = openPackage(bytesOf(path), DEFAULT_LIMITS, ["wordprocessing", "presentation", "spreadsheet"]);
  if (!read.ok) return null;
  return packageParts(read.doc).flatMap((p) => {
    const x = partXml(read.doc, p.name);
    if (x?.ok !== true) return [];
    const xml = x.xml.text.replace(FIELD_CODE, "");
    const attributes = [...xml.matchAll(/="([^"]*)"/gu)].map((m) => m[1] ?? "").join(" ");
    const texts = [...new Set([xml, xml.replace(STRUCK, "")])].map((t) => t.replace(/<[^>]*>/gu, ""));
    return [...texts, attributes].map((t) => wordsOf(decodeText(t)));
  });
}

/** The words of a file of text, its tags' and those between them; none of one that is not there, or is no text. */
function writtenIn(path: string): string[][] {
  const stat = statSync(path, { throwIfNoEntry: false });
  if (stat?.isFile() !== true || stat.size > TEXT) return [];
  const text = readFileSync(path, "utf8");
  return [text, text.replace(/<[^>]*>/gu, "")].map(wordsOf);
}

/** The lines for the words told so. `changed`: the documents that the turn changed or made; `others`: copies of those that
 *  were there; `written`: what the session's tools wrote. */
export function notAsTold(changed: readonly string[], others: readonly string[], written: () => readonly string[], reply: string, nameOf: (path: string) => string): string[] {
  const kinds = changed.map((f) => kindOf(f));
  if (changed.length === 0 || kinds.some((k) => k !== "docx" && k !== "pptx")) return [];
  const told = quoted(reply);
  if (told.length === 0) return [];
  const read = [...changed, ...others.filter((f) => kindOf(f) !== "pdf")].map(saidIn);
  if (read.includes(null)) return [];
  const texts = [...written(), ...(reply.match(NAMED) ?? [])].map((f) => resolve(f)).filter((f) => kindOf(f) === null);
  const parts = [...read.flatMap((r) => r ?? []), ...[...new Set(texts)].flatMap(writtenIn)];
  const [whole, bare] = [parts.map(run).join("\n"), parts.map(unnumbered).join("\n")];
  const names = [...changed, ...others].map((f) => run(wordsOf(basename(f)))).join("\n");
  const missing = told.filter((q) => {
    const words = wordsOf(q);
    return ![whole, names].some((t) => t.includes(run(words))) && !bare.includes(unnumbered(words));
  });
  const [one] = changed;
  const where = changed.length === 1 && one !== undefined ? `"${nameOf(one)}"` : "any document here";
  return missing.length === 0
    ? []
    : [
        `Your answer tells the person that the text now says ${missing.map((q) => `"${q}"`).join(" and ")}, and those words stand nowhere in ${where}, its notes, comments and headers included. Where the file was written anew after that change, the change was lost: make it again, or tell them what the file says.`,
      ];
}
