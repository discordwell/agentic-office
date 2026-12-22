// A Word file cut down to less than half its words, and words changed without a record in a file that keeps one of each
// change, or whose other changes were recorded.
import { mainDocumentPart, namedPart, related, relationshipsOf, revisionsOf, tracksRevisions } from "../../core/index.ts";
import { cut, type Finding } from "./things.ts";
import type { TextPara, ParaPairs, WordRead } from "./word-read.ts";

const NAMED = 3;
const quotes = (ps: readonly TextPara[]): string =>
  `${ps.slice(0, NAMED).map((p) => `"${cut(p.said)}"`).join(", ")}${ps.length > NAMED ? ` and ${ps.length - NAMED} more` : ""}`;

const signs = (r: WordRead): string[] => revisionsOf(r.doc).entries.map((e) => `${e.kind} ${e.author} ${e.date} ${e.text}`);

/** The changes the new file records and the old one did not, by their words. */
function recorded(was: WordRead, now: WordRead): string {
  const had = new Set(signs(was));
  return revisionsOf(now.doc)
    .entries.filter((e) => !had.has(`${e.kind} ${e.author} ${e.date} ${e.text}`))
    .map((e) => e.text.replace(/\s+/gu, " "))
    .join("\n");
}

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
      seen: `it holds ${has} words and held ${had}: ${quotes(parts.length > 0 ? parts : cuts)} are gone`,
      fix: "Put back what nobody asked to have taken out",
      rank: 1,
    },
  ];
}

const pendingOf = (p: TextPara): string[] => (p.body?.pending ?? []).map((e) => `${e.kind} ${e.author} ${e.date} ${e.text}`);

/** The share of a text's paragraphs past which it was changed all over. */
const ALL_OVER = 0.25;
const FEW = 5;
const bag = (text: string): string[] => text.match(/[\p{L}\p{N}]+/gu) ?? [];
/** The words of `a` that `b` does not hold as often. */
function beyond(a: readonly string[], b: readonly string[]): string[] {
  const left = Map.groupBy(b, (w) => w);
  return a.filter((w) => left.get(w)?.pop() === undefined);
}

/** Whether a paragraph's words are what they were with some of its pending changes taken or turned down. */
function answered(from: TextPara, words: string): boolean {
  const pending = from.body?.pending ?? [];
  const [had, has] = [bag(from.words), bag(words)];
  const said = bag(pending.map((e) => e.text).join(" "));
  return pending.length > 0 && beyond(beyond(had, has), said).length === 0 && beyond(beyond(has, had), said).length === 0;
}

export function unrecorded(was: WordRead, now: WordRead, pairs: ParaPairs): Finding[] {
  const settings = namedPart(was.doc, related(relationshipsOf(was.doc, mainDocumentPart(was.doc)), "settings"));
  const tracks = tracksRevisions(settings);
  const tracked = recorded(was, now);
  if (!tracks && tracked === "" && signs(was).length === 0) return [];
  const told = bag(tracked);
  const isNew = (to: TextPara, from: TextPara | null): boolean => {
    const had = new Set(from === null ? [] : pendingOf(from));
    return pendingOf(to).some((e) => !had.has(e));
  };
  const changed = [
    ...[...pairs.to].filter(([a, b]) => a.words !== b.words && !isNew(b, a) && !answered(a, b.words)).map(([, b]) => b),
    ...pairs.fresh.filter((p) => !isNew(p, null)),
    ...[...pairs.cut].filter((p) => beyond(bag(p.words), told).length > 0 && !answered(p, "")),
  ];
  // A text changed all over is a version of its own, made from this one.
  if (changed.length === 0 || (!tracks && changed.length > Math.max(FEW, now.paras.length * ALL_OVER))) return [];
  const why = tracks ? "the file records each change" : tracked === "" ? "the file holds tracked changes still to be answered" : "other changes were recorded";
  return [
    {
      key: `unrecorded ${changed.map((p) => p.words.slice(0, 40)).join("|")}`,
      at: "the text",
      seen: `${why}, and ${changed.length === 1 ? "a paragraph was" : `${changed.length} paragraphs were`} changed without a record: ${quotes(changed)}`,
      fix: "Make the change as a tracked change, or say in your reply where the file changed",
      rank: 2,
    },
  ];
}
