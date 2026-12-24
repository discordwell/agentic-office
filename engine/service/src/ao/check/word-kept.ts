// A Word file cut down to less than half its words, and words changed without a record in a file that keeps one of each
// change, or whose other changes were recorded.
import { asideIn, mainDocumentPart, namedPart, related, relationshipsOf, tracksRevisions, type Said } from "../../core/index.ts";
import { paired } from "./pairs.ts";
import { cut, type Finding } from "./things.ts";
import type { ParaPairs, WordRead } from "./word-read.ts";
import { pendingIn, records, refused, type Raw } from "./word-refused.ts";

const NAMED = 3;
const quotes = (texts: readonly string[]): string =>
  `${texts.slice(0, NAMED).map((t) => `"${cut(t)}"`).join(", ")}${texts.length > NAMED ? ` and ${texts.length - NAMED} more` : ""}`;

/** Words of the old text below which a short file is a short file, not one cut down. */
const LONG = 200;
const wordCount = (r: WordRead): number => r.paras.reduce((n, p) => n + p.words.split(" ").filter((w) => w !== "").length, 0);

/**
 * More than half of the text gone. A paragraph or a part taken out is what people ask for and see; this is what a cut
 * that ran too far leaves.
 */
export function mostGone(was: WordRead, now: WordRead, pairs: ParaPairs): Finding[] {
  const [had, has] = [wordCount(was), wordCount(now)];
  if (had < LONG || has * 2 > had) return [];
  const still = new Set(now.paras.map((p) => p.words));
  const cuts = [...pairs.cut].filter((p) => !still.has(p.words));
  const parts = cuts.filter((p) => p.heading !== null);
  return [
    {
      key: "most words gone",
      at: "the text",
      seen: `it holds ${has} words and held ${had}: ${quotes((parts.length > 0 ? parts : cuts).map((p) => p.said))} are gone`,
      fix: "",
      rank: 1,
    },
  ];
}

/** The share of a text's paragraphs past which it was changed all over. */
const ALL_OVER = 0.25;
const FEW = 5;
/** A text without its spaces, and without those of no width, which LibreOffice puts beside a picture that was moved. */
const dense = (text: string): string => text.replace(/[\s\u200b]+/gu, "");

/**
 * Whether a paragraph's words are what they were with some of its pending changes taken or turned down, or typed over,
 * and some of `aside`, the changes set aside in comments, taken.
 */
function answered({ pieces }: Raw, words: string, aside: readonly Said[]): boolean {
  if (aside.length === 0 && !pieces.some((p) => p.pending)) return false;
  const [old, now] = [dense(pieces.map((p) => p.text).join("")), dense(words)];
  const left = aside.map((s) => ({ out: dense(s.deleted), put: dense(s.inserted), by: dense(s.beside?.words ?? ""), before: s.beside?.before === true }));
  const pending = new Map<number, number>();
  let start = 0;
  for (const p of pieces) {
    const { length } = dense(p.text);
    if (p.pending) pending.set(start, start + length);
    start += length;
  }
  // How much of the new words each way of answering the changes accounts for, by how far the old ones are read.
  const ends = Array.from({ length: old.length + 1 }, () => new Set<number>());
  ends[0]?.add(0);
  for (const [i, here] of ends.entries()) {
    for (const s of left) {
      if (s.out === "" ? !(s.before ? old.startsWith(s.by, i) : old.slice(0, i).endsWith(s.by)) : !old.startsWith(s.out, i)) continue;
      for (const at of [...here]) if (now.startsWith(s.put, at)) ends[i + s.out.length]?.add(at + s.put.length);
    }
    const past = pending.get(i);
    if (past !== undefined) for (const at of here) ends[past]?.add(at);
    for (const at of here) if (i < old.length && old[i] === now[at]) ends[i + 1]?.add(at + 1);
  }
  return ends.at(-1)?.has(now.length) === true;
}

/** A paragraph's words before anybody's insertion: what differs in those alone is a change of what was recorded. */
const before = ({ pieces }: Raw): string => dense(pieces.flatMap((p) => (p.put ? [] : [p.text])).join(""));

const bare = (words: string): string[] => words.split(" ").map((w) => w.replace(/^[^\p{L}\p{N}]+|[^\p{L}\p{N}]+$/gu, "")).filter((w) => w !== "");
/** The words of a paragraph that it did not have. */
function putIn(old: Raw, now: Raw): string {
  const had = new Set(bare(old.text));
  return bare(now.text).filter((w) => !had.has(w)).join(" ");
}

/**
 * Words changed without a record: what differs from the old text once every change the new file records, and the old
 * one did not, is refused.
 */
export function unrecorded(was: WordRead, now: WordRead): Finding[] {
  const settings = namedPart(was.doc, related(relationshipsOf(was.doc, mainDocumentPart(was.doc)), "settings"));
  const tracks = tracksRevisions(settings);
  const old = pendingIn(was);
  const recorded = records(now, old);
  if (!tracks && pendingIn(now).size === 0) return [];
  const { to, cut: gone, fresh } = paired(refused(was, old), refused(now, old), (p) => p.text);
  const aside = [...was.view.wdoc.comments.values()].flatMap((c) => asideIn(was.view.wdoc, c)?.said ?? []);
  const other = [...to].filter(([a, b]) => a.text !== b.text && !answered(a, b.text, aside) && before(a) !== before(b));
  const put = new Map(other.map(([a, b]) => [b, putIn(a, b)]));
  const changed = [...put.keys(), ...fresh, ...[...gone].filter((p) => !answered(p, "", aside))];
  // A text changed all over is a version of its own, made from this one.
  if (changed.length === 0 || (!tracks && changed.length > Math.max(FEW, now.paras.length * ALL_OVER))) return [];
  const why = tracks ? "the file records each change" : recorded ? "other changes were recorded" : "the file holds tracked changes still to be answered";
  return [
    {
      key: `unrecorded ${changed.map((p) => `${p.text.slice(0, 40)}\t${put.get(p) ?? ""}`).join("|")}`,
      at: "the text",
      seen: `${why}, and ${changed.length === 1 ? "a paragraph was" : `${changed.length} paragraphs were`} changed without a record: ${quotes(changed.map((p) => p.text))}`,
      fix: "Make the change as a tracked change, or say in your reply where the file changed",
      rank: 2,
    },
  ];
}
