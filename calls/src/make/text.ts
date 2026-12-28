// The words of a new Word file as a program writes them in one go, in the notation of `read`: with notes under them,
// captions that count themselves, references to those, a list of contents, and places to fill in. The text goes in with
// a sign of its own in the place of each of these, and the writers of `change` put each in where its sign stands.
import { builtinNamed, findStyle, readDocument, type MadeLike } from "@agentic-office/service/core";
import { lookSaid } from "@agentic-office/service/folder";
import { changeWord } from "../change.ts";
import { openedFile } from "../file.ts";
import { linesOf } from "../session.ts";
import type { Edit, Note, Refusal, Refused, WordEdit } from "../types.ts";

/** The first of the signs that no text has, from Unicode's private ones. */
const FIRST = 0xe000;

interface NoteAsked {
  readonly sign: string;
  readonly ends: boolean;
  readonly words: string;
}
interface CaptionAsked {
  readonly sign: string;
  readonly label: string;
  /** Its number as the text has it, and as it comes to: the captions of one label count from 1. */
  readonly written: string;
  readonly number: number;
  /** What stands before its label, "[Caption · centered] ", and after its number, ": Meals". */
  readonly look: string;
  readonly rest: string;
}
interface Parted {
  readonly text: string;
  readonly notes: readonly NoteAsked[];
  readonly captions: readonly CaptionAsked[];
  readonly refs: readonly { readonly sign: string; readonly to: string }[];
  readonly contents: readonly { readonly sign: string; readonly title: string | null }[];
}

const NOTE = /^\[\^(e?\w+)\]: ?(.*)$/u;
const MARK = /(?<!\\)\[\^(e?\w+)\]/gu;
const CAPTION = /^(\[[^\]]*\] )?(\p{L}[^⟦:]*?) ?⟦field SEQ: "(\d+)"⟧(.*)$/u;
const REF = /⟦field REF: "([^"]+)"⟧/gu;
const CONTENTS = /^(?:\[[^\]]*\] )?⟦(?:field TOC|table of contents)\b[^⟧]*⟧$/u;

const refusal = (code: string, said: string): Refusal => ({ edit: null, code, said });

/** The text with a sign for each of these, and what each stands for. */
function parted(text: string): Parted | readonly Refusal[] {
  let next = FIRST;
  const sign = (): string => String.fromCodePoint(next++);
  const refused: Refusal[] = [];
  const all = text.replace(/\r\n?/gu, "\n").split("\n");
  const words = new Map(all.flatMap((l) => ((m) => (m === null ? [] : [[m[1] ?? "", m[2] ?? ""] as const]))(NOTE.exec(l))));
  const notes: NoteAsked[] = [];
  const captions: CaptionAsked[] = [];
  const refs: { sign: string; to: string }[] = [];
  const contents: { sign: string; title: string | null }[] = [];
  const out: string[] = [];
  const marked = new Set<string>();
  const inline = (line: string): string =>
    line
      .replace(MARK, (mark, id: string) => {
        const said = words.get(id);
        if (said === undefined) refused.push(refusal("note_without_words", `${mark} has no words: write them on a line of their own, "${mark}: …".`));
        if (marked.has(id)) refused.push(refusal("note_twice", `${mark} stands twice: a note has one mark, and another note another number.`));
        marked.add(id);
        const own = sign();
        notes.push({ sign: own, ends: id.startsWith("e"), words: said ?? "" });
        return own;
      })
      .replace(REF, (_, to: string) => {
        const own = sign();
        refs.push({ sign: own, to });
        return own;
      });
  for (const line of all) {
    if (NOTE.test(line)) continue;
    const caption = CAPTION.exec(line);
    if (CONTENTS.test(line)) {
      // A heading right over the list is its title, and no entry of it.
      const title = /^#+ (.+)$/u.exec(out.at(-1) ?? "")?.[1] ?? null;
      if (title !== null) out.pop();
      const own = sign();
      contents.push({ sign: own, title });
      out.push(own);
    } else if (caption !== null) {
      const [, look = "", label = "", written = "", rest = ""] = caption;
      const own = sign();
      captions.push({ sign: own, label, written, number: captions.filter((c) => c.label === label).length + 1, look, rest: inline(rest) });
      out.push(own);
    } else out.push(inline(line));
  }
  for (const id of words.keys()) if (!marked.has(id)) refused.push(refusal("note_without_mark", `No line has the mark [^${id}]: write it right after the words that the note is about.`));
  for (const { to } of refs) if (!captions.some((c) => `${c.label} ${c.written}` === to)) refused.push(refusal("no_such_caption", `"${to}" is no caption of this text: a reference names one by its label and its number, as "Table 1".`));
  return refused.length > 0 ? refused : { text: out.join("\n"), notes, captions, refs, contents };
}

/** Whether brackets say how a line looks: by a look, a style that the file or Word has, or a section's paper. */
const looks = (inside: string, isStyle: (name: string) => boolean): boolean =>
  inside.split(" · ").some((part) => lookSaid(part) !== null || isStyle(part) || /^(?:section \d|lang )/u.test(part));

/** The text with "[Client]" and "[x]" at the start of a line or a cell as words, where they name no look: they are places to fill in, or signs. */
function withPlaces(text: string, isStyle: (name: string) => boolean): string {
  const asWords = (piece: string): string => {
    const [, inside = "", after = ""] = /^\[([^\]^\\][^\]]*)\](?= |$)(.*)$/su.exec(piece) ?? [];
    // Brackets that nothing follows name a place, though a style is called so: "[Title]".
    const isLook = inside === "" || after.startsWith(" ⟦") || (after.trim() === "" ? inside.split(" · ").some((p) => lookSaid(p) !== null) : looks(inside, isStyle));
    return isLook ? piece : `\\${piece}`;
  };
  return text
    .split("\n")
    .map((line) => (line.startsWith("| ") ? line.split(/(?<=(?<!\\)\| )/u).map((cell) => ((m) => (m === null ? cell : asWords(m[1] ?? "") + (m[2] ?? "")))(/^(.*?)( \| ?| \|)?$/su.exec(cell))).join("") : asWords(line)))
    .join("\n");
}

interface Writing {
  readonly author: string;
  readonly now: Date;
  readonly like: MadeLike;
}
type Written = { readonly ok: true; readonly file: Uint8Array; readonly notes: readonly Note[] } | Refused;

/** `start`, a file of one empty line, with this text in it. */
export async function textWritten(start: Uint8Array, given: string, { author, now, like }: Writing): Promise<Written> {
  const file = await openedFile(start);
  if (!file.ok) return { ok: false, refused: [file.refused] };
  const { sheet } = readDocument(file.file.doc);
  const asked = parted(withPlaces(given, (name) => findStyle(sheet, name, "paragraph").ok || builtinNamed(name, "paragraph") !== null));
  if ("length" in asked) return { ok: false, refused: asked };
  const { text, notes, captions, refs, contents } = asked;
  const [line] = (await linesOf(file.file)).lines.filter((l) => l.part === "body");
  if (line === undefined) throw new Error("a new file has no line to write on");

  let made: { readonly file: Uint8Array; readonly notes: readonly Note[] } = { file: start, notes: [] };
  const refused: Refusal[] = [];
  const step = async (edits: readonly Edit[], first = false): Promise<void> => {
    if (edits.length === 0 || refused.length > 0) return;
    const r = await changeWord(made.file, edits, { author, tracked: false, onlyAsked: false, now }, first ? like : undefined);
    if (r.ok) made = { file: r.file, notes: [...made.notes, ...r.notes] };
    else refused.push(...r.refused.map((x) => ({ ...x, edit: null })));
  };
  /** The line of the file as it is now that has this sign. */
  const lineOf = async (): Promise<(sign: string) => string> => {
    const opened = await openedFile(made.file);
    const lines = opened.ok ? (await linesOf(opened.file)).lines : [];
    return (sign) => lines.find((l) => l.text.includes(sign))?.line ?? "";
  };

  // A table in the place of the empty line would take that line's look: it goes after it, and the line goes.
  await step(text.startsWith("|") ? [{ after: line.line, text }, { remove: line.line }] : [{ line: line.line, text }], true);
  if (captions.length > 0) {
    const at = await lineOf();
    await step(captions.flatMap((c): WordEdit[] => [{ after: at(c.sign), caption: `${c.rest.replace(/^[:.]? */u, "")}${c.sign}`, label: c.label }, { remove: at(c.sign) }]));
    const now = await lineOf();
    // A caption that is to look or read otherwise than one of its file's own.
    const own = (c: CaptionAsked): string => `${c.look === "" ? "[Caption] " : c.look}${c.label} ⟦field SEQ: "${c.number}"⟧${c.rest}`;
    await step(captions.filter((c) => !/^\[Caption(?: · keep with next)?\] $|^$/u.test(c.look) || !/^: |^$/u.test(c.rest)).map((c) => ({ line: now(c.sign), text: own(c) + c.sign })));
  }
  if (notes.length > 0) {
    const at = await lineOf();
    await step(notes.map((n): WordEdit => (n.ends ? { endnote: at(n.sign), text: n.words, on: n.sign } : { footnote: at(n.sign), text: n.words, on: n.sign })));
  }
  await step([
    ...refs.map(({ sign, to }): WordEdit => {
      const caption = captions.find((c) => `${c.label} ${c.written}` === to);
      return { find: sign, text: `⟦field REF: "${caption?.label ?? ""} ${caption?.number ?? ""}"⟧` };
    }),
    ...[...notes, ...captions].map(({ sign }): WordEdit => ({ find: sign, text: "" })),
  ]);
  if (contents.length > 0) {
    const at = await lineOf();
    await step(contents.flatMap(({ sign, title }): WordEdit[] => [{ after: at(sign), contents: title === null ? {} : { title } }, { remove: at(sign) }]));
  }
  return refused.length > 0 ? { ok: false, refused } : { ok: true, ...made };
}
