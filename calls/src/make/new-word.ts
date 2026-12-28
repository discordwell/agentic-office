// make, a new Word file: in the look of another one, with its styles, paper and heads and none of its words, or plain on
// the paper of its language, and with words of its own where some are given.
import { countried } from "@agentic-office/contracts/marks";
import { authored, DEFAULT_LIMITS, docxLike, docxStarter, languageOfWords, openPackage, otherScript, paperOfLanguage, partXml, replaceParts, savePackage, type MadeLike } from "@agentic-office/service/core";
import type { OpenDocument } from "@agentic-office/contracts";
import type { PartName } from "@agentic-office/types";
import { changeWord } from "../change.ts";
import { openedFile } from "../file.ts";
import { linesOf } from "../session.ts";
import type { Refused } from "../types.ts";
import type { MadeBase, WordNew } from "./types.ts";

const STYLES = "/word/styles.xml" as PartName;
/** Whose a comment in the text is where no author is named, as Word has it. */
const NOBODY = "Author";
const refused = (code: string, said: string): Refused => ({ ok: false, refused: [{ edit: null, code, said }] });

function opened(bytes: Uint8Array): OpenDocument {
  const r = openPackage(bytes, DEFAULT_LIMITS);
  if (!r.ok) throw new Error(r.refusal.detail);
  return r.doc;
}

/** ao's own new file, in this language and on the paper of its country. */
function plain(language: string | undefined, text: string): Uint8Array {
  const spoken = language ?? languageOfWords(text);
  const tag = spoken === null || spoken === "en" ? null : (language ?? countried(spoken));
  const paper = tag === null ? (otherScript(text) ? "a4" : "letter") : (paperOfLanguage(tag) ?? "letter");
  const bytes = docxStarter(paper);
  const doc = opened(bytes);
  const styles = tag === null ? undefined : partXml(doc, STYLES);
  if (tag === null || styles?.ok !== true) return bytes;
  const made = replaceParts(doc, [{ part: STYLES, text: styles.xml.text.replace(/(<w:lang\b[^>]*\bw:val=")[^"]*"/u, `$1${tag}"`) }]);
  return made.ok ? savePackage(made.doc) : bytes;
}

const isLanguage = (tag: string): boolean => {
  try {
    return Intl.getCanonicalLocales(tag).length === 1;
  } catch {
    return false;
  }
};

export async function wordNew({ like, text = "", language, author, now = new Date() }: WordNew): Promise<MadeBase | Refused> {
  if (language !== undefined && !isLanguage(language)) return refused("no_language", `"${language}" is no language: write it as "en-GB" or "de".`);
  const from: MadeLike | string = like === undefined ? { bytes: plain(language, text), lists: [], table: null } : docxLike(like);
  if (typeof from === "string") return refused("look_unreadable", `The file in \`like\` does not read as a Word file: ${from}.`);
  const start = savePackage(authored(opened(from.bytes), author ?? null, now));
  if (text === "") return { ok: true, format: "word", file: start, notes: [] };
  const file = await openedFile(start);
  if (!file.ok) return { ok: false, refused: [file.refused] };
  const [line] = (await linesOf(file.file)).lines.filter((l) => l.part === "body");
  if (line === undefined) throw new Error("a new file has no line to write on");
  // A table in the place of the empty line would take that line's look: it goes after it, and the line goes.
  const edits = text.startsWith("|") ? [{ after: line.line, text }, { remove: line.line }] : [{ line: line.line, text }];
  const made = await changeWord(start, edits, { author: author ?? NOBODY, tracked: false, onlyAsked: false, now }, from);
  if (!made.ok) return { ok: false, refused: made.refused.map((r) => ({ ...r, edit: null })) };
  return { ok: true, format: "word", file: made.file, notes: made.notes };
}
