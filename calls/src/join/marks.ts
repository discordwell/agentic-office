// The marks that come in two halves, as those round the words a comment or a bookmark stands on, or round words that
// were moved: a file in which one lost its other half is not given back. Half marks that the files came with are left.
import { commentText, viewOf } from "@agentic-office/service/core";
import type { Layout } from "../layout.ts";

const MARKS = /<w:(commentRange|commentReference|bookmark|moveFromRange|moveToRange)(Start|End)?\b[^>]*>/gu;
const attribute = (tag: string, name: string): string => new RegExp(`\\sw:${name}=(?:"([^"]*)"|'([^']*)')`, "u").exec(tag)?.slice(1).find((x) => x !== undefined) ?? "";

interface Halves {
  name: string;
  starts: number[];
  ends: number[];
  references: number[];
}

/** What is wrong with a file's marks, by what each is in it, and named for a person: by a comment's author and first words, or a bookmark's name. */
function brokenIn({ doc }: Layout): Map<string, string> {
  const { stories, comments } = viewOf(doc).wdoc;
  const out = new Map<string, string>();
  const placed = new Set<string>();
  const names = new Set<string>();
  const called = (id: string): string => {
    const c = comments.get(id);
    const words = c === undefined ? "" : commentText(viewOf(doc).wdoc, id);
    return `the comment "${words.length > 40 ? `${words.slice(0, 40)}…` : words}"${c === undefined || c.author === "" ? "" : ` by ${c.author}`}`;
  };
  for (const { named } of stories) {
    const all = new Map<string, Halves>();
    for (const m of named.t.source.matchAll(MARKS)) {
      const [tag, kind = "", half] = m;
      const id = attribute(tag, "id");
      const key = `${kind.startsWith("comment") ? "comment" : kind} ${id}`;
      const own = all.get(key) ?? { name: "", starts: [], ends: [], references: [] };
      all.set(key, own);
      own.name ||= attribute(tag, "name");
      (half === "Start" ? own.starts : half === "End" ? own.ends : own.references).push(m.index);
    }
    for (const [key, { name, starts, ends, references }] of all) {
      const [kind = "", id = ""] = key.split(" ");
      const said = kind === "comment" ? called(id) : kind === "bookmark" ? `the bookmark ${name === "" ? id : `"${name}"`}` : "words that were moved";
      const own = kind === "bookmark" ? `bookmark ${name}` : key;
      if (starts.length !== ends.length || starts.length > 1 || (starts[0] ?? 0) > (ends[0] ?? 0)) out.set(own, said);
      if (kind === "bookmark" && name !== "" && names.size === names.add(name).size) out.set(own, said);
      if (kind !== "comment") continue;
      if (references.length !== 1 || !comments.has(id) || (starts[0] ?? 0) > (references[0] ?? 0)) out.set(own, said);
      placed.add(id);
    }
  }
  // An answer goes with its comment, and some programs give it no marks.
  for (const [id, c] of comments) if (!placed.has(id) && c.replyTo === null) out.set(`comment ${id}`, called(id));
  return out;
}

/** What a join broke of that: what neither `now`, by the same number, nor `theirs`, by the same words, has so. */
export function brokenMarks(file: Layout, now: Layout, theirs: Layout): string[] {
  const broken = brokenIn(file);
  if (broken.size === 0) return [];
  const [mine, others] = [brokenIn(now), new Set(brokenIn(theirs).values())];
  return [...broken].flatMap(([key, said]) => (mine.has(key) || others.has(said) ? [] : [said]));
}
