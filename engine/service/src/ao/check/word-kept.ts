// A Word file cut down to less than half its words, and words changed without a record in a file that keeps one of each
// change, or whose other changes were recorded.
import { mainDocumentPart, namedPart, related, relationshipsOf, tracksRevisions } from "../../core/index.ts";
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
const dense = (text: string): string => text.replace(/\s+/gu, "");

/** Whether a paragraph's words are what they were with some of its pending changes taken or turned down, or typed over. */
function answered({ pieces }: Raw, words: string): boolean {
  const now = dense(words);
  if (!pieces.some((p) => p.pending)) return false;
  // How much of the words each way of answering the changes so far accounts for.
  let ends = new Set([0]);
  for (const p of pieces) {
    const text = dense(p.text);
    const taken = [...ends].flatMap((at) => (now.startsWith(text, at) ? [at + text.length] : []));
    ends = new Set(p.pending ? [...ends, ...taken] : taken);
  }
  return ends.has(now.length);
}

/** A paragraph's words before anybody's insertion: what differs in those alone is a change of what was recorded. */
const before = ({ pieces }: Raw): string => dense(pieces.flatMap((p) => (p.put ? [] : [p.text])).join(""));

/**
 * Words changed without a record: what differs from the old text once every change the new file records, and the old
 * one did not, is refused.
 */
export function unrecorded(was: WordRead, now: WordRead): Finding[] {
  const settings = namedPart(was.doc, related(relationshipsOf(was.doc, mainDocumentPart(was.doc)), "settings"));
  const tracks = tracksRevisions(settings);
  const old = pendingIn(was);
  const recorded = records(now, old);
  if (!tracks && !recorded && old.size === 0) return [];
  const { to, cut: gone, fresh } = paired(refused(was, old), refused(now, old), (p) => p.text);
  const changed = [
    ...[...to].filter(([a, b]) => a.text !== b.text && !answered(a, b.text) && before(a) !== before(b)).map(([, b]) => b),
    ...fresh,
    ...[...gone].filter((p) => !answered(p, "")),
  ];
  // A text changed all over is a version of its own, made from this one.
  if (changed.length === 0 || (!tracks && changed.length > Math.max(FEW, now.paras.length * ALL_OVER))) return [];
  const why = tracks ? "the file records each change" : recorded ? "other changes were recorded" : "the file holds tracked changes still to be answered";
  return [
    {
      key: `unrecorded ${changed.map((p) => p.text.slice(0, 40)).join("|")}`,
      at: "the text",
      seen: `${why}, and ${changed.length === 1 ? "a paragraph was" : `${changed.length} paragraphs were`} changed without a record: ${quotes(changed.map((p) => p.text))}`,
      fix: "Make the change as a tracked change, or say in your reply where the file changed",
      rank: 2,
    },
  ];
}
