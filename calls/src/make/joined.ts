// make, Word files joined into one, each as it looks or all in the look of one more (core/join).
import type { OpenDocument } from "@agentic-office/contracts";
import { authored, BEHIND_SAID, DEFAULT_LIMITS, docxLike, joinDocuments, openPackage, savePackage, type Behind, type JoinFile } from "@agentic-office/service/core";
import { factsOf, openedFile, type WordFile } from "../file.ts";
import type { Laid } from "../layout.ts";
import { linesOf } from "../session.ts";
import type { Note, Refusal, Refused } from "../types.ts";
import type { MadeJoined, WordOfParts } from "./types.ts";

const EDITING = { readOnly: "no changes", comments: "comments only", forms: "filling in forms", trackedChanges: "tracked changes only" } as const;
const behindSaid = (name: string, what: Behind): string =>
  what.k === "protection" ? `Not in the new file from ${name}: its protection (${EDITING[what.editing]}).` : `Not in the new file from ${name}: ${BEHIND_SAID[what.k]}.`;

/** The file whose look all take, emptied of its words, and of its heads where the parts keep theirs. */
function lookOf(like: Uint8Array, bare: boolean): JoinFile | Refusal {
  const no = (said: string): Refusal => ({ edit: null, code: "look_unreadable", said: `The file in \`like\` does not read as a Word file: ${said}.` });
  const made = docxLike(like, bare);
  if (typeof made === "string") return no(made);
  const opened = openPackage(made.bytes, DEFAULT_LIMITS);
  return opened.ok ? { name: "like", doc: opened.doc } : no(opened.refusal.detail);
}

/** The body's lines of each part: the sections it has, one part after another. */
function linesByPart(body: readonly Laid[], ends: readonly (string | null)[], sections: readonly number[]): Laid[][] {
  let from = 0;
  let done = 0;
  return sections.map((count) => {
    done += count;
    const end = ends[done - 1] ?? null;
    const at = end === null ? body.length : body.findIndex((l) => l.line === end) + 1;
    const own = body.slice(from, at);
    from = at;
    return own;
  });
}

export async function wordJoined({ parts, like, heads = "own", pageNumbers = "own", author, now = new Date() }: WordOfParts): Promise<MadeJoined | Refused> {
  if (parts.length === 0) return { ok: false, refused: [{ edit: null, code: "no_parts", said: "`parts` names no file: give one or more." }] };
  const refused: Refusal[] = [];
  const given = await Promise.all(parts.map(({ file }) => openedFile(file)));
  const files = parts.flatMap(({ name, title = true, newPage = true }, k): JoinFile[] => {
    const opened = given[k];
    if (opened === undefined) return [];
    if (!opened.ok) {
      refused.push({ ...opened.refused, edit: k, said: `${name}: ${opened.refused.said}` });
      return [];
    }
    const later = k > 0;
    const on = { page: later && !newPage, heads: heads === "one" ? later || like !== undefined : later && !newPage, numbers: later && (pageNumbers === "through" || !newPage) };
    return [{ name, doc: opened.file.doc, on, untitled: !title }];
  });
  const look = like === undefined ? null : lookOf(like, heads === "own");
  if (look !== null && "code" in look) refused.push(look);
  if (refused.length > 0 || (look !== null && "code" in look)) return { ok: false, refused };
  const made = joinDocuments(files, look);
  if (!made.ok) return { ok: false, refused: made.why.map((w) => cannot(parts.findIndex((p) => p.name === w.file), w)) };
  const done = await dated(made.bytes, author ?? null, now);
  const { lines, ends } = done;
  const own = linesByPart(lines, ends, made.sections);
  const notes: Note[] = [
    ...made.behind.map(({ file, what }) => ({ code: `without_${what.k === "mailMerge" ? "merge" : what.k}`, line: null, said: behindSaid(parts[file]?.name ?? "", what) })),
    ...parts.flatMap(({ name, title }, k) => (title === false && made.titles[k] === null ? [{ code: "no_title", line: own[k]?.[0]?.line ?? null, said: `${name} begins with no title line, so all of it is in the new file.` }] : [])),
    ...(look === null || made.styles.length === 0 ? [] : [{ code: "own_styles", line: null, said: `The file in \`like\` has none of these styles, which look as in their own files: ${[...new Set(made.styles)].join(", ")}.` }]),
    ...(made.uncounted.length === 0 ? [] : [{ code: "captions_left", line: null, said: `These captions show the numbers of their own part still, as they stand in text boxes or had other numbers than Word counts: ${made.uncounted.join(", ")}. Word counts them through when its fields are updated.` }]),
    ...(made.captionsListed ? [{ code: "caption_list_left", line: null, said: "A list of captions, as of tables, shows the numbers that they had in their own part, until its fields are updated: F9 in the list does so." }] : []),
  ];
  return {
    ok: true,
    format: "word",
    file: done.file,
    parts: parts.map(({ name }, k) => ({ name, from: own[k]?.[0]?.line ?? null, to: own[k]?.at(-1)?.line ?? null, title: made.titles[k] ?? null })),
    notes,
  };
}

const cannot = (part: number, why: { readonly file: string | null; readonly detail: string }): Refusal => ({
  edit: part < 0 ? null : part,
  code: "cannot_join",
  said: why.file === null ? `The files cannot be joined: ${why.detail}.` : `${why.file} ${why.detail}.`,
});

/** The file made now, with its body's lines and the line that ends each section. */
async function dated(bytes: Uint8Array, author: string | null, now: Date): Promise<{ readonly file: Uint8Array; readonly lines: readonly Laid[]; readonly ends: readonly (string | null)[] }> {
  const joined: WordFile = await wordFile(bytes);
  const doc: OpenDocument = authored(joined.doc, author, now);
  const file = savePackage(doc);
  const layout = await linesOf(await wordFile(file));
  return { file, lines: layout.lines.filter((l) => l.part === "body"), ends: factsOf(layout).sections.map((s) => s.line) };
}

async function wordFile(bytes: Uint8Array): Promise<WordFile> {
  const opened = await openedFile(bytes);
  if (!opened.ok) throw new Error(opened.refused.said);
  return opened.file;
}
